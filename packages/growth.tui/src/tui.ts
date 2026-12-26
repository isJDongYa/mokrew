#!/usr/bin/env node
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
import { readPartialSnapshot, readSnapshot } from '@mokrew/workbench/action-results';
import { readAccountStatus, readConversationReferences, readMessageQueue, readMessageReceipt, readReceipt, readRuntimeConnection, readSession, readTemplate, readWorkbenchRecord, readWorkbenchRecords, readWorkspace } from '@mokrew/contracts/action-results';
import { optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { setOptionalField, omitUndefined, optionalField, itemAt, finite, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { defaultAppearance, readAppearance } from '@mokrew/contracts/appearance';
import { accountPage } from '@mokrew/contracts/account';
import type { AccountStatus } from '@mokrew/contracts/account';
import type { RuntimeConnection, SshPrompt } from '@mokrew/contracts/server';
import { approvalTargetLabel, providerModels, withDefaultThinking, canAssociateWorkspace, checkingGoal, defaultPromptId, errorText, resumableTurn } from '@mokrew/contracts/schema';
import type { ModelSelection, Session, WorkbenchRecord, Workspace } from '@mokrew/contracts/schema';
import { diagnosticLifetimeMs, diagnosticMessage, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import { pendingMessages, queueCommand, type PendingItem, type PendingAction } from '@mokrew/contracts/pending';
import { mergeReferences, parseReferences, referenceKey, referenceLabel } from '@mokrew/contracts/references';
import type { ConversationReference } from '@mokrew/contracts/references';
import type { TuiDirection, TuiFrame, TuiInput, TuiNavigation, TuiRect, TuiSurface, TuiTextEditor } from '@mokrew/contracts/tui';
import { atomicWrite } from '@mokrew/storage';
import { connectionInterrupted, connectLocal, dataDirectory, storagePaths } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { openInteractiveRuntime } from '@mokrew/tree/runtime-service';
import { withTuiFramework } from '@mokrew/tree/startup';
import { activeTurn, canSteer, editQueuedDraft, keepQueueEdit, pendingLabels, queueEditCommand, staleQueueEdit,
  composerActionLabels, composerButtons, composerContext, composerModels, composerPermission,
  composerPermissions, confirmSubmission, goalStateLabel, hasComposerContent, prepareSubmission, readSystemPrompt, resolveSessionHome,
  clearDraftRequest, editDraft, readComposerDraft, selectedSystemPrompt, sessionInputs, SessionDiagnosticView, submittingDraft, systemPromptOption } from '@mokrew/workbench/session-ui';
import type { DiagnosticSource, DraftInput, SendMode } from '@mokrew/workbench/session-ui';
import { archivedSessionTreeRows, followEvents, sessionDraftKey, sessionTreeRows } from '@mokrew/workbench/workbench';
import type { SessionTreeRow } from '@mokrew/workbench/workbench';
import { ComposerReferences } from '@mokrew/workbench/composer-references';
import type { ReferenceCandidate } from '@mokrew/workbench/composer-references';
import { fuzzyName } from '@mokrew/contracts/paths';
import { approvalForSession, createApprovalReview } from '@mokrew/workbench/approval-ui';
import { ApprovalPanel } from './approval-panel.js';
import { QuestionPanel } from './question-panel.js';
import { QuestionForms } from '@mokrew/workbench/question-ui';
import { pendingQuestions } from '@mokrew/contracts/questions';
import { accountMethods, accountPolicyLinks, accountSecurityUrl, say, thinkingChoices } from '@mokrew/workbench/workbench-ui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import { palettes } from '@mokrew/workbench/theme/theme';
import { ConversationBody, clean, goalTone } from './conversation.js';
import { executionElapsed, turnActivity } from '@mokrew/workbench/tool-ui';
import { showToolInput } from './tool-input.js';
import { SettingsPage } from './settings.js';
import type { Form, MenuSearch } from './settings.js';
import { PanelSelection, pageKey, withInsertion } from './panel-selection.js';
import { View } from './view.js';
import type { Choice, PageRegion, Pages, ViewStyles } from './view.js';

type TreePage = 'tree' | 'archive';
type Page = TreePage | 'conversation' | 'settings';
const pageLabels: readonly (readonly [Page, Label])[] = [
  ['tree', 'sessionTree'], ['conversation', 'session'], ['settings', 'settings'], ['archive', 'archive'],
];
function permissionLabel(mode: ReturnType<typeof composerPermission>) {
  const option = composerPermissions.find(([value]) => value === mode);
  if (!option) throw new Error('未知权限模式 ' + mode);
  return option[1];
}
type DraftWrite = { slot: string; workspace?: string; session?: string; value: DraftInput };
type RecoveryDraft = DraftWrite & { composerRevision: number };
type Position = Pages & { anchor?: { id: string; inset: number; row?: number }; leading?: number };
type Preference = { page: Page; session?: string; workspace?: string; folds: string[]; archiveFolds: string[];
  homeModels?: Record<string, ModelSelection>;
  positions?: Record<string, Position>; lang?: string; theme?: 'light' | 'dark' };
function isPosition(value:unknown):value is Position {
  if(!isObject(value)||!finite(value.v)||!finite(value.h)||(value.follow!==undefined&&typeof value.follow!=='boolean')
      ||(value.leading!==undefined&&!finite(value.leading)))return false;
  const {anchor}=value;
  return anchor===undefined || isObject(anchor)&&typeof anchor.id==='string'&&finite(anchor.inset)
    &&(anchor.row===undefined||finite(anchor.row));
}

function isSelection(value:unknown):value is ModelSelection {
  if(!isObject(value)||typeof value.modelId!=='string'||typeof value.providerId!=='string')return false;
  const {thinking}=value;
  return thinking===undefined || isObject(thinking) && (thinking.level===undefined||typeof thinking.level==='string')
    && (thinking.mode===undefined||thinking.mode==='on'||thinking.mode==='off'||thinking.mode==='auto')
    && (thinking.budget===undefined||finite(thinking.budget));
}

function preferences(value:unknown):Partial<Preference> {
  if(!isObject(value))return {};
  const page=pageLabels.find(([id])=>id===value.page)?.[0];
  if(!page)return {};
  const result:Partial<Preference>={page};
  if(typeof value.session==='string')result.session=value.session;
  if(typeof value.workspace==='string')result.workspace=value.workspace;
  if(typeof value.lang==='string')result.lang=value.lang;
  if(value.theme==='dark'||value.theme==='light')result.theme=value.theme;
  if(strings(value.folds))result.folds=value.folds;
  if(strings(value.archiveFolds))result.archiveFolds=value.archiveFolds;
  if(isObject(value.positions)){
    const positions:Record<string,Position>={};
    for(const [key,item] of Object.entries(value.positions))if(isPosition(item))positions[key]=item;
    result.positions=positions;
  }
  if(isObject(value.homeModels)){
    const models:Record<string,ModelSelection>={};
    for(const [key,item] of Object.entries(value.homeModels))if(isSelection(item))models[key]=item;
    result.homeModels=models;
  }
  return result;
}

type Layer = { id: string; title: string; rows(): Choice[]; status?: string; preferred?: string; anchor?: string; turnId?: string;
  command?: CommandPalette; dropdown?: Dropdown; approval?: ApprovalPanel; questions?: QuestionPanel };
type CommandPalette = { editor: TuiTextEditor; selection: PanelSelection; error?: string };
type CommandCandidate = { value: string; label: string; detail?: string };
type Dropdown = { choices: readonly Choice[]; selection: PanelSelection; current?: string;
  filter?: { editor: TuiTextEditor; mode: MenuSearch } };
type Editing = { id: string; model: TuiTextEditor; change(value: string): void; multiline: boolean; composer?: boolean; secret?: boolean };
type RuntimeSwitch = { action: 'use'; id: string } | { action: 'disconnect' };
type SshControls = { client: Client; state: RuntimeConnection };
type TreeCache = { sessions: Snapshot['sessions']; workspaces: Snapshot['workspaces']; folds: string[]; rows: SessionTreeRow[] };
const textRows = (lines: string[]): Choice[] => lines.map((label, i) => ({ id: 'text:' + i, label, disabled: true, use() {} }));

function direction(name: string): name is TuiDirection {
  return name === 'up' || name === 'down' || name === 'left' || name === 'right';
}
const newDraft = (): DraftInput => ({ text: '', references: [] });

function tagName(ref: ConversationReference, full = false): string {
  const prefix = { directory: '@@', file: '@', skill: '/', resource: '+', text: '§ ', document: '▤ ' }[ref.kind];
  const label = referenceLabel(ref);
  const path = 'path' in ref ? ref.path : 'id' in ref ? ref.id : undefined;
  return prefix + clean(label + (full && path && path !== label ? ' · ' + path : ''));
}

class Tui {
  private invalidTags = new Set<string>();
  private preference: Preference = { page: 'tree', folds: [], archiveFolds: [] };
  private readonly drafts = new Map<string, DraftInput>();
  private readonly questionForms = new Map<string, QuestionForms>();
  private readonly draftEditors = new Map<string, TuiTextEditor>();
  private readonly expandedInput = new Set<string>();
  private readonly draftRevisions = new Map<string, number>();
  private readonly dirtyDrafts = new Map<string, DraftWrite>();
  private readonly unsynced = new Map<string, RecoveryDraft>();
  private readonly pendingDrafts = new Map<string, { timer: ReturnType<typeof setTimeout>; write: DraftWrite }>();
  private readonly draftWrites = new Map<string, Promise<WorkbenchRecord>>();
  private readonly navigation = new Map<string, TuiNavigation>();
  private readonly pages = new Map<string, Pages>();
  private readonly layers: Layer[] = [];
  private readonly body: ConversationBody;
  private readonly settings: SettingsPage;
  private readonly completion: ComposerReferences;
  private readonly lifetime = new AbortController();
  private switchRuntime?: (next: RuntimeSwitch) => void;
  private remoteOffline = false;
  private readonly treeCache = new Map<TreePage, TreeCache>();
  private view?: View;
  private referenceView: View | undefined;
  private editing: Editing | undefined;
  private openingField: string | undefined;
  private pageFocus: string | undefined;
  private preferenceTimer: ReturnType<typeof setTimeout> | undefined;
  private serial = Promise.resolve();
  private snapshotRequest: Promise<void> | undefined;
  private stopped = false;
  private exit?: () => void;
  private pending: 'sending' | 'stopping' | undefined;
  private steerTurnId: string | undefined;
  private checkingReferences = 0;
  private status = '';
  private statusTone: 'danger' | 'warning' | 'muted' = 'muted';
  private statusTimer?: ReturnType<typeof setTimeout>;
  private readonly diagnostics = new SessionDiagnosticView();
  private localAccount?: AccountStatus;
  private retryAttempt: { session: string; turnId: string; requestId: string } | undefined;
  private resumeEditing: string | undefined;
  private mcpInputShown: string | undefined;
  private nextLayer = 0;

  constructor(readonly client: Client, private data: Snapshot, readonly path: string, drafts: WorkbenchRecord[],
    private readonly surface: TuiSurface,
    private readonly exitAffectsOthers: () => Promise<boolean>, private readonly ssh?: SshControls,
    private readonly accountClient?: Client) {
    this.body = new ConversationBody(surface);
    this.settings = new SettingsPage(this);
    this.completion = new ComposerReferences(this.call, () => surface.repaint('input'));
    this.acceptDrafts(drafts);
    this.restoreDrafts();
    try {
      if (!existsSync(path)) return;
      const saved:unknown=JSON.parse(readFileSync(path,'utf8'));
      this.preference = { ...this.preference, ...preferences(saved) };
    } catch { /* The default session tree is available without preferences. */ }
  }

  tr = (key: Label, values?: Record<string, string | number>): string => say(this.language(), key, values);
  snapshot = (): Snapshot => this.data;
  showText = (title: string, lines: string[]): void => this.textDialog(title, lines);
  private appearance() {
    return readAppearance(this.data.settings, { ...defaultAppearance,
      language: this.preference.lang ?? defaultAppearance.language, theme: this.preference.theme ?? defaultAppearance.theme });
  }
  language(): string { return this.appearance().language }
  notify = (message: string, tone: 'danger' | 'warning' | 'muted' = 'muted'): void => {
    clearTimeout(this.statusTimer);
    this.status = diagnosticMessage(message);
    this.statusTone = tone;
    if (!this.status) return;
    this.statusTimer = setTimeout(() => {
      this.status = '';
      if (!this.stopped) this.surface.repaint();
    }, diagnosticLifetimeMs);
    this.statusTimer.unref();
  };
  call = (action: string, args?: Record<string, unknown>, signal?: AbortSignal) =>
    this.client.call(action, args, signal ?? this.lifetime.signal);
  async setLanguage(language: string): Promise<void> {
    if (language === this.language()) return;
    await this.call('settings.set', { values: { appearance: { language } } });
    await this.refresh();
  }

  private remember(): void {
    clearTimeout(this.preferenceTimer);
    this.preferenceTimer = setTimeout(() => this.save(), 180);
  }
  private save(): void {
    clearTimeout(this.preferenceTimer);
    this.preferenceTimer = undefined;
    try {
      const { page, session, workspace, folds, archiveFolds, positions, lang, theme } = this.preference;
      atomicWrite(this.path, JSON.stringify({ page, session, workspace, folds, archiveFolds, positions, lang, theme }));
    } catch (error) { this.notify(errorText(error), 'danger'); this.surface.repaint() }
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
    return resolveSessionHome(this.data.workspaces, this.data.defaultWorkspaceId, { ...optionalField('workspace', this.preference.workspace) });
  }
  private draftKey(): string { return this.currentSession()?.id ?? sessionDraftKey(this.home()) }
  private draft(): DraftInput { return this.drafts.get(this.draftKey()) ?? newDraft() }
  private acceptDrafts(records: readonly WorkbenchRecord[]): void {
    const available = new Set(records.filter(record => record.kind === 'composer').map(record => record.slot));
    for (const key of this.draftRevisions.keys()) {
      if (!available.has(key) && !this.dirtyDrafts.has(key) && !this.draftWrites.has(key)
        && !this.drafts.get(key)?.submission
        && !(this.editing?.composer && key === this.draftKey())) {
        this.draftRevisions.delete(key);
        this.drafts.delete(key);
      }
    }
    for (const record of records) {
      if (record.kind !== 'composer' || this.pendingDrafts.has(record.slot) || this.draftWrites.has(record.slot) || this.dirtyDrafts.has(record.slot)) continue;
      if (this.editing?.composer && record.slot === this.draftKey()) continue;
      if (record.revision < (this.draftRevisions.get(record.slot) ?? 0)) continue;
      const draft=readComposerDraft(record.value);
      if(!draft)continue;
      this.drafts.set(record.slot, draft);
      this.draftRevisions.set(record.slot, record.revision);
    }
  }
  // Only keep unsynchronised composer drafts on disk. Never submit a recovered draft
  // automatically, and retain its original request ID for receipt reconciliation.
  private restoreDrafts(): void {
    const file = this.path + '.drafts';
    if (!existsSync(file)) return;
    try {
      const saved:unknown=JSON.parse(readFileSync(file, 'utf8'));
      if(!isList(saved))throw new Error('Invalid composer draft list');
      for (const item of saved) {
        if(!isObject(item)||typeof item.slot!=='string'||!item.slot||!finite(item.composerRevision)
            ||!Number.isSafeInteger(item.composerRevision))continue;
        const value=readComposerDraft(item.value);
        if(!value)continue;
        const write:RecoveryDraft={slot:item.slot,value,composerRevision:item.composerRevision};
        if(typeof item.session==='string')write.session=item.session;
        if(typeof item.workspace==='string')write.workspace=item.workspace;
        if (write.slot !== (write.session ?? sessionDraftKey(write))) continue;
        this.unsynced.set(write.slot, write);
        this.dirtyDrafts.set(write.slot, write);
        this.drafts.set(write.slot, write.value);
      }
    } catch { this.notify(this.tr('draftRecoveryFailed'), 'danger') }
  }
  private storeDrafts(): void {
    try {
      const file = this.path + '.drafts';
      if (this.unsynced.size) atomicWrite(file, JSON.stringify([...this.unsynced.values()]));
      else rmSync(file, { force: true });
    } catch { this.notify(this.tr('draftRecoveryFailed'), 'danger') }
  }
  private retainDraft(write: DraftWrite): void {
    if (this.dirtyDrafts.get(write.slot)?.value !== write.value) return;
    const composerRevision = this.unsynced.get(write.slot)?.composerRevision ?? this.draftRevisions.get(write.slot) ?? 0;
    this.unsynced.set(write.slot, { ...write, composerRevision });
    this.storeDrafts();
  }
  private syncDrafts(): void {
    for (const write of this.unsynced.values()) {
      if (this.draftWrites.has(write.slot) || this.pendingDrafts.has(write.slot)) continue;
      void this.writeDraft(write).catch((error: unknown) => this.draftError(error));
    }
  }
  private draftError(error: unknown): void {
    this.notify(connectionInterrupted(error) ? this.tr('disconnected') : errorText(error), 'danger');
    this.surface.repaint();
  }
  private setDraft(value: DraftInput, trackSubmission = true): void {
    if (!hasComposerContent(value)) this.steerTurnId = undefined;
    const slot = this.draftKey();
    const prior = this.drafts.get(slot);
    if (trackSubmission && !value.submission && prior?.submission) {
      value = { ...value, pendingRequestId: prior.submission.requestId };
    }
    this.drafts.set(slot, value);
    const write = this.draftWrite();
    this.dirtyDrafts.set(slot, write);
    clearTimeout(this.pendingDrafts.get(slot)?.timer);
    const timer = setTimeout(() => {
      this.pendingDrafts.delete(slot);
      void this.writeDraft(write).catch((error: unknown) => this.draftError(error));
    }, 300);
    this.pendingDrafts.set(slot, { timer, write });
  }
  private draftWrite(value = this.draft()): DraftWrite {
    const session = this.currentSession()?.id;
    return { slot: this.draftKey(), ...(session !== undefined && { session }), ...optionalField('workspace', session ? undefined : this.home().workspace),
      value: { ...structuredClone(value), references: parseReferences(value.references) } };
  }
  private writeDraft(write: DraftWrite, signal?: AbortSignal, guard = !!write.value.queueEdit): Promise<WorkbenchRecord> {
    const previous = this.draftWrites.get(write.slot);
    const persist = async () => {
      const saving = signal ?? AbortSignal.any([this.lifetime.signal, AbortSignal.timeout(sendConfirmationMs)]);
      const saved = await this.call('workbench.save', {
        kind: 'composer', ...write, composerRevision: guard ? this.draftRevisions.get(write.slot) ?? 0 : undefined,
      }, saving).then(readWorkbenchRecord);
      this.draftRevisions.set(write.slot, saved.revision);
      if (this.dirtyDrafts.get(write.slot)?.value === write.value) {
        this.dirtyDrafts.delete(write.slot);
        if (this.unsynced.delete(write.slot)) this.storeDrafts();
      }
      return saved;
    };
    const task = (previous ? previous.then(persist, persist) : Promise.resolve().then(persist)).catch((error: unknown) => {
      this.retainDraft(write);
      throw error;
    });
    this.draftWrites.set(write.slot, task);
    const settled = () => { if (this.draftWrites.get(write.slot) === task) this.draftWrites.delete(write.slot) };
    void task.then(settled, settled);
    return task;
  }
  private async checkInvalid(value: DraftInput): Promise<void> {
    const { session, workspace } = this.draftWrite();
    await Promise.all(value.references.map(async ref => {
      try {
        await this.call('reference.validate', { session, workspace, references: parseReferences([ref]) }, AbortSignal.timeout(2500));
        this.invalidTags.delete(referenceKey(ref));
      } catch (error) {
        if (!connectionInterrupted(error) && !(error instanceof Error && error.name === 'TimeoutError')) this.invalidTags.add(referenceKey(ref));
      }
    }));
  }
  private restoreEditor(value: DraftInput, revision?: number): void {
    this.closeLayers();
    this.completion.close(true);
    if (revision === undefined) this.setDraft(value, false);
    else {
      this.drafts.set(this.draftKey(), value);
      this.draftRevisions.set(this.draftKey(), revision);
    }
    this.draftEditors.delete(this.draftKey());
    this.editing = undefined;
    this.openingField = 'composer';
  }
  private async changePending(session: Session, action: PendingAction, item?: PendingItem, position?: number): Promise<void> {
    if (this.pending || this.draftKey() !== session.id) return;
    const draft = this.draft();
    const saving = action === 'edit';
    if (saving && !draft.queueEdit) return;
    if (action === 'withdraw' && (draft.queueEdit || draft.submission || draft.pendingRequestId || draft.replace || draft.directive)) {
      this.notify(this.tr('queueConflict'), 'danger');
      return;
    }
    this.pending = 'sending';
    this.surface.repaint('input');
    try {
      let draftRevision = 0;
      if (saving || action === 'withdraw') {
        const write = this.draftWrite(draft);
        clearTimeout(this.pendingDrafts.get(write.slot)?.timer);
        this.pendingDrafts.delete(write.slot);
        this.dirtyDrafts.set(write.slot, write);
        draftRevision = (await this.writeDraft(write, undefined, true)).revision;
      }
      const command = saving ? queueEditCommand(session.id, draft) : queueCommand(session, action, item, position);
      const result = await this.call('message.queue', { ...command, destination: 'composer', draftRevision }).then(readMessageQueue);
      if (result.restored) {
        const restored=readComposerDraft(result.restored.value);
        if(!restored)throw new Error(this.tr('draftRecoveryFailed'));
        this.restoreEditor(restored, result.restored.revision);
        if (saving) this.notify(this.tr('queueSaved'));
      }
      await this.refresh();
    } catch (error) {
      if (saving) await this.checkInvalid(draft);
      throw error;
    } finally { this.pending = undefined }
  }
  private queueMenu(): void {
    if (!this.currentSession()) return;
    this.layer(this.tr('tuiQueue'), () => {
      const session = this.currentSession();
      if (!session) return [];
      const items = pendingMessages(session);
      const count = items.filter(item => item.kind === 'queued').length;
      const choices: Choice[] = items.map(item => ({
        id: 'pending:' + item.input.requestId,
        label: item.id + '  ' + this.tr(pendingLabels[item.kind]) + (item.position ? ' ' + item.position : '') + ' · '
          + (item.input.source.kind === 'goal' ? this.tr('goalContinuation')
            : clean(item.input.text.trim().replace(/\s+/gu, ' ') || item.input.references.map(referenceLabel).join(', '))),
        use: () => this.queueActions(session, item, count),
      }));
      if (!items.length) choices.push({ id: 'none', label: this.tr('queueEmpty'), disabled: true, use() {} });
      choices.push({ id: 'pause', label: this.tr(session.queuePaused ? 'resumeQueue' : 'pauseQueue'),
        use: () => this.changePending(session, session.queuePaused ? 'resume' : 'pause') });
      if (count) choices.push({ id: 'clear', label: this.tr('clearQueue'), use: () => this.menu(this.tr('clearQueueConfirm'), [
        { id: 'cancel', label: this.tr('cancel'), use() {} },
        { id: 'confirm', label: this.tr('confirm'), use: () => this.changePending(session, 'clear') },
      ]) });
      return choices;
    });
  }
  private queueActions(session: Session, item: PendingItem, count: number): void {
    const choices: Choice[] = [];
    const add = (label: Label, action: PendingAction, position?: number) => choices.push({ id: label, label: this.tr(label),
      use: () => this.changePending(session, action, item, position) });
    if (item.kind === 'queued') {
      choices.push({ id: 'edit', label: this.tr('edit'), use: () => {
        const value = editQueuedDraft(this.draft(), item);
        if (value) this.restoreEditor(value);
        else this.notify(this.tr('queueConflict'), 'danger');
      } });
      if (activeTurn(session)?.status === 'running' && !session.replacement) add('queueSteer', 'steer');
      if (item.position !== undefined) {
        if (item.position > 2) add('queueFirst', 'move', 1);
        if (item.position > 1) add('queueUp', 'move', item.position - 1);
        if (item.position < count) add('queueDown', 'move', item.position + 1);
      }
    }
    if (item.kind === 'undelivered') add('queueRecover', 'recover');
    if (['supplement', 'queued', 'undelivered'].includes(item.kind)) {
      add('queueWithdraw', 'withdraw');
      add('queueRemove', 'remove');
    }
    choices.push({ id: 'details', label: this.tr('queueDetails'), use: () => this.textDialog(item.id,
      [...clean(item.input.source.kind === 'goal' ? this.tr('goalContinuation') : item.input.text).split('\n'),
        ...item.input.references.map(ref => tagName(ref, true))]) });
    this.menu(item.id + ' · ' + this.tr(pendingLabels[item.kind]), choices);
  }
  private composerState(session = this.currentSession(), selection = this.chatModels(session).selection) {
    return composerButtons(this.draft(), session, Boolean(selection), this.pending, Boolean(this.checkingReferences), this.steerTurnId);
  }
  private turnActionMenu(): void {
    const session = this.currentSession();
    const { action, turnId, menu, disabled, stopLabel } = this.composerState(session);
    if (!turnId || this.pendingReview(session) || (!menu.length && action !== 'stop')) return;
    const choices: Choice[] = menu.filter(mode => mode !== 'stop').map(mode => ({
      id: mode, label: this.tr(composerActionLabels[mode]), disabled,
      use: () => {
        const latest = this.composerState();
        if (latest.turnId !== turnId || !latest.menu.includes(mode)) return;
        this.steerTurnId = mode === 'steer' ? turnId : undefined;
        this.startEditing();
      },
    }));
    choices.push({ id: 'stop', label: this.tr(stopLabel), use: () => this.stop(turnId) });
    const selected = action === 'queue' || action === 'steer' ? action : undefined;
    this.menu(this.tr('turnActions'), choices, selected, 'primary');
    const layer = this.activeLayer();
    if (layer) layer.turnId = turnId;
  }
  private async send(mode?: SendMode): Promise<void> {
    const session = this.currentSession();
    const id = session?.id;
    const turn = activeTurn(session);
    const draft = this.draft();
    if (mode === 'steer' && !canSteer(session, draft)) return;
    if (draft.directive && session?.goal && !draft.submission) {
      this.removeDirective();
      this.goalMenu(session);
      return;
    }
    const ui = this.composerState(session);
    if (ui.waiting || this.pendingReview()) { this.approval(); return }
    if (staleQueueEdit(session, draft)) { this.alternatives(); return }
    if (this.checkingReferences || ui.busy || (!ui.canSend && !ui.retry)) return;
    if (draft.queueEdit && session) {
      if (!mode) await this.changePending(session, 'edit');
      return;
    }
    if (!session && !ui.retry && draft.template && !this.systemPrompt().available) {
      this.notify(this.tr('tuiPromptUnavailable'), 'danger');
      this.chooseSystemPrompt();
      return;
    }
    const inputFocused = Boolean(this.editing?.composer || this.nav('conversation').activeId === 'primary');
    const requested = mode ?? (ui.action === 'steer' ? 'steer' : draft.replace ? 'replace' : 'send');
    const submission = !mode && draft.submission ? draft.submission
      : prepareSubmission(draft, requested, randomUUID, id ? undefined : this.home(), id ? undefined : this.language(),
        requested === 'steer' ? turn?.id : undefined);
    const value = submittingDraft(draft, submission);
    const write = this.draftWrite(value);
    const submittedFrom = this.data;
    this.drafts.set(write.slot, value);
    this.dirtyDrafts.set(write.slot, write);
    clearTimeout(this.pendingDrafts.get(write.slot)?.timer);
    this.pendingDrafts.delete(write.slot);
    this.steerTurnId = undefined;
    this.pending = 'sending';
    this.surface.repaint('input');
    try {
      const saved = await this.writeDraft(write);
      const result = await confirmSubmission(signal => this.call('message.send', {
        composer: { key: saved.key, revision: saved.revision }, ...submission, session: id, model: this.chatModels(session).selection,
        text: value.text, references: write.value.references, expectedTurnId: value.replace?.turnId, expectedInputId: value.replace?.requestId,
      }, signal).then(readReceipt), async signal => (await this.call('message.receipt',
        { requestId: submission.requestId, optional: true }, signal).then(readMessageReceipt))?.receipt, { reconcile: Boolean(value.pendingRequestId) });
      if (value.pendingRequestId && result.submissionId !== submission.submissionId) {
        this.setDraft(clearDraftRequest(value), false);
        this.notify(this.tr('previousDraftAccepted'));
        return;
      }
      this.drafts.delete(write.slot);
      this.draftRevisions.delete(write.slot);
      this.dirtyDrafts.delete(write.slot);
      this.draftEditors.delete(write.slot);
      this.editing = undefined;
      const positions = this.preference.positions ??= {};
      positions[result.sessionId] = { v: 0, h: 0, follow: true };
      if (!id) await this.openSession(result.sessionId, submittedFrom);
      if (inputFocused) this.openingField = 'composer';
    } catch (error) {
      await this.checkInvalid(value);
      throw error;
    } finally { this.pending = undefined }
  }
  private async retryGeneration(): Promise<void> {
    const session = this.currentSession();
    const turn = resumableTurn(session);
    if (!session || !turn || this.pending) return;
    if (this.retryAttempt?.session !== session.id || this.retryAttempt.turnId !== turn.id) {
      this.retryAttempt = { session: session.id, turnId: turn.id, requestId: randomUUID() };
    }
    const attempt = this.retryAttempt;
    this.pending = 'sending';
    this.surface.repaint('input');
    try {
      await confirmSubmission(signal => this.call('message.retry', attempt, signal).then(readReceipt),
        async signal => (await this.call('message.receipt',
          { requestId: attempt.requestId, optional: true }, signal).then(readMessageReceipt))?.receipt);
      this.retryAttempt = undefined;
      await this.refresh();
    } finally { this.pending = undefined }
  }
  private async stop(turnId: string | undefined): Promise<void> {
    const session = this.currentSession();
    if (!session || !turnId || this.pending || this.composerState(session).turnId !== turnId) return;
    this.pending = 'stopping';
    this.surface.repaint('input');
    try { await this.call('session.stop', { id: session.id, turnId }) }
    finally { this.pending = undefined }
  }

  private closeLayer(): void {
    const layer = this.layers.pop();
    if (!layer) return;
    this.navigation.delete(layer.id);
    this.pages.delete(layer.id);
    for (const id of this.pages.keys()) if (id.startsWith(layer.id + ':')) this.pages.delete(id);
    if (this.editing?.id.startsWith(layer.id + ':')) this.editing = undefined;
  }
  private closeLayers(): void { while (this.layers.length) this.closeLayer() }
  private layer(title: string, rows: Layer['rows']): Layer {
    const layer = { id: 'layer:' + ++this.nextLayer, title, rows };
    this.layers.push(layer);
    return layer;
  }
  menu = (title: string, choices: Choice[], preferred?: string, anchor?: string, search?: MenuSearch): void => {
    if (anchor || search) {
      const dropdown: Dropdown = omitUndefined({ choices, selection: new PanelSelection(preferred), current: preferred,
        filter: search ? { editor: this.surface.editor(''), mode: search } : undefined });
      const layer = this.layer(title, () => this.dropdownChoices(dropdown));
      layer.dropdown = dropdown;
      setOptionalField(layer, 'anchor', anchor);
    } else {
      const layer = this.layer(title, () => choices.length ? choices : [{ id: 'empty', label: this.tr('none'), disabled: true, use() {} }]);
      setOptionalField(layer, 'preferred', preferred);
    }
  };
  private dropdownChoices(dropdown: Dropdown, value = dropdown.filter?.editor.value): Choice[] {
    const query = value?.trim();
    if (!query) return [...dropdown.choices];
    return dropdown.choices.flatMap(choice => {
      const label = fuzzyName(choice.label, query);
      const detail = choice.detail && fuzzyName(choice.detail, query);
      return label !== undefined ? [{ choice, score: label }]
        : typeof detail === 'number' ? [{ choice, score: detail + 4 }] : [];
    }).sort((first, second) => first.score - second.score).map(entry => entry.choice);
  }
  private textDialog(title: string, lines: string[]): void {
    this.layer(title, () => textRows(lines));
  }
  form = (form: Form): void => {
    const values = Object.fromEntries(form.fields.map(field => [field.id, field.value ?? field.options?.[0]?.value ?? '']));
    const layer = this.layer(form.title, () => [
      ...form.fields.map(field => {
        const id = layer.id + ':' + field.id;
        const value = values[field.id] ?? '';
        const shown = field.secret ? '•'.repeat(Math.min(12, value.length)) : field.options?.find(option => option.value === value)?.label ?? value;
        const label = this.editing?.id === id ? field.label : field.label + ' · ' + shown.replaceAll('\n', ' ↵ ') + (field.options ? ' ▾' : '');
        return { id, label, close: false, use: () => {
          if (field.options) this.menu(field.label, field.options.map(option => ({ id: option.value, label: option.label,
            use: () => { values[field.id] = option.value } })), value, id);
          else this.editing = { id, model: this.surface.editor(value), multiline: Boolean(field.multiline), ...optionalField('secret', field.secret),
            change: next => { values[field.id] = next } };
        } };
      }),
      ...(form.test ? [{ id: 'test', label: this.tr('testConnection'), close: false, use: async () => {
        layer.status = this.tr('running');
        this.surface.repaint('input');
        try { if (form.test) layer.status = await form.test({ ...values }) } catch (error) { layer.status = errorText(error) }
      } }] : []),
      { id: 'save', label: this.tr(form.submit ?? 'save'), use: () => form.save({ ...values }) },
    ]);
  };
  private ask(title: string, apply: (text: string) => unknown | Promise<unknown>, value = ''): void {
    this.form({ title, fields: [{ id: 'value', label: title, value }], save: next => apply(next.value ?? '') });
  }
  private pageMenu(): void {
    this.completion.close(true);
    if (this.activeLayer()?.title === this.tr('pageMenu')) { this.closeLayer(); return }
    this.closeLayers();
    this.menu(this.tr('pageMenu'), pageLabels.map(([page, label]) => ({
      id: 'page:' + page, label: this.tr(label),
      use: () => this.openPage(page),
    })), 'page:' + this.preference.page, 'page-menu');
  }
  private openPage(page: Page): void {
    this.mcpInputShown = undefined;
    this.closeLayers();
    this.completion.close();
    this.editing = undefined;
    this.resumeEditing = undefined;
    this.preference.page = page;
    this.diagnostics.open(page === 'conversation' ? this.currentSession()?.id : undefined, this.data);
    this.remember();
  }
  private async openSession(id: string, submittedFrom?: DiagnosticSource): Promise<void> {
    await this.refresh();
    if (!this.data.sessions.some(item => item.id === id && !item.archive)) {
      await this.refresh();
      if (!this.data.sessions.some(item => item.id === id && !item.archive)) throw new Error(this.tr('sessionUnavailable'));
    }
    this.preference.session = id;
    setOptionalField(this.preference, 'workspace', this.currentSession()?.workspaceId ?? this.preference.workspace);
    this.diagnostics.open(id, this.data, submittedFrom);
    this.openPage('conversation');
  }
  private newSession(workspace?: string): void {
    const selected = workspace ?? (this.preference.page === 'tree' ? this.home().workspace : this.currentSession()?.workspaceId) ?? this.home().workspace;
    delete this.preference.session;
    setOptionalField(this.preference, 'workspace', resolveSessionHome(this.data.workspaces, this.data.defaultWorkspaceId, { ...optionalField('workspace', selected) }).workspace);
    this.openPage('conversation');
    this.openingField = 'composer';
  }
  private chooseWorkspace(apply: (workspace: Workspace) => unknown | Promise<unknown>, excluded?: string, anchor?: string): void {
    this.menu(this.tr('chooseWorkspace'), this.data.workspaces.filter(item => item.id !== excluded).map(workspace => ({
      id: workspace.id, label: workspace.name, ...optionalField('detail', workspace.path), use: () => apply(workspace),
    })), this.home().workspace, anchor, 'field');
  }
  private workspacePicker(): void {
    this.chooseWorkspace(workspace => { this.preference.workspace = workspace.id; this.remember() }, undefined, 'workspace');
  }
  private systemPrompt() {
    return selectedSystemPrompt(this.data, this.currentSession(), this.draft().template, this.language());
  }
  private chooseSystemPrompt(): void {
    if (this.currentSession() || this.pending === 'sending') return;
    const apply = (template?: string) => {
      if (!this.currentSession() && this.pending !== 'sending' && this.draft().template !== template) {
        this.setDraft(editDraft(this.draft(), { template }));
      }
    };
    const locale = this.language();
    const selected = this.draft().template ?? defaultPromptId;
    const defaultEntry = this.data.templates.find(item => item.id === defaultPromptId);
    this.menu(this.tr('systemPrompt'), [
      { id: defaultPromptId, label: this.tr('defaultSystemPrompt'), ...optionalField('detail', defaultEntry?.name), use: () => apply() },
      ...this.data.templates.filter(item => item.id !== defaultPromptId).map(item => {
        const { available } = systemPromptOption(item, locale);
        const detail = available ? [item.category, item.id].filter(Boolean).join(' · ') : this.tr('tuiPromptLanguageUnavailable');
        return { id: item.id, label: item.name, detail, disabled: !available, use: () => apply(item.id) };
      }),
    ], selected, 'system-prompt', 'field');
  }
  private async showSystemPrompt(): Promise<void> {
    const session = this.currentSession();
    const prompt = this.systemPrompt();
    const value = await readSystemPrompt(prompt, session?.promptLanguage ?? this.language(),
      args => this.call('template.show', args).then(readTemplate));
    if (!value) throw new Error(this.tr('tuiPromptUnavailable'));
    const lines = [[value.name, value.id, value.language].filter(Boolean).join(' · '), '', value.body,
      ...(session && !session.template && session.systemPrompt ? ['', this.tr('tuiSessionInstructions'), session.systemPrompt] : [])];
    const source = clean(lines.join('\n').replace(/\r\n?/gu, '\n')).split('\n');
    let width = 0;
    let rows: Choice[] = [];
    this.layer(this.tr('systemPrompt'), () => {
      const next = Math.max(1, Math.min(78, this.surface.size().columns - 2) - 6);
      if (next !== width) {
        width = next;
        rows = textRows(source.flatMap(line => line ? this.surface.wrap(line, width) : ['']));
      }
      return rows;
    });
  }
  private tree(page: TreePage = 'tree'): SessionTreeRow[] {
    const { sessions, workspaces, defaultWorkspaceId } = this.data;
    const folds = this.treeFolds(page);
    const cached = this.treeCache.get(page);
    if (cached?.sessions === sessions && cached.workspaces === workspaces && cached.folds === folds) return cached.rows;
    const rows = page === 'archive' ? archivedSessionTreeRows(workspaces, sessions, new Set(folds))
      : sessionTreeRows(workspaces, sessions, new Set(folds), defaultWorkspaceId);
    this.treeCache.set(page, { sessions, workspaces, folds, rows });
    return rows;
  }
  private treeFolds(page: TreePage): string[] { return page === 'archive' ? this.preference.archiveFolds : this.preference.folds }
  private fold(page: TreePage, row: SessionTreeRow): void {
    const folds = this.treeFolds(page);
    const next = folds.includes(row.key) ? folds.filter(key => key !== row.key) : [...folds, row.key];
    if (page === 'archive') this.preference.archiveFolds = next;
    else this.preference.folds = next;
    this.remember();
  }
  private treeActions(row: SessionTreeRow, context = false): void {
    if (row.kind === 'workspace') {
      const workspace = row.workspace;
      this.menu(workspace?.name ?? this.tr('unassignedWorkspace'), [
        { id: 'new', label: this.tr('newSession'), use: () => this.newSession(workspace?.id) },
        ...(workspace ? [{ id: 'select', label: this.tr('useToolWorkspace'), use: () => this.call('workspace.select', { id: workspace.id }) }] : []),
      ]);
      return;
    }
    const session = row.session;
    const actions: Choice[] = [{ id: 'open', label: this.tr('enterSession'), use: () => this.openSession(session.id) }];
    if (context) actions.push(
      { id: 'rename', label: this.tr('rename'), use: () => this.ask(this.tr('name'), name =>
        this.call('session.rename', { id: session.id, name }), session.name) },
      ...(canAssociateWorkspace(session) ? [{ id: 'associate', label: this.tr('associateWorkspace'), use: () => this.chooseWorkspace(
        workspace => this.call('session.associate', { id: session.id, workspace: workspace.id }), session.workspaceId) }] : []),
      { id: 'stop', label: this.tr('stop'), disabled: !session.activeTurnId && !checkingGoal(session), use: () => this.call('session.stop', { id: session.id }) },
    );
    actions.push({ id: 'archive', label: this.tr('archive'), use: () => this.changeArchive('add', session.id) });
    this.menu(session.name, actions, undefined, 'tree:' + row.key);
  }

  private archiveActions(session: Session): void {
    this.menu(session.name, [
      { id: 'restore', label: this.tr('restore'), use: () => this.changeArchive('restore', session.id) },
      { id: 'delete', label: this.tr('delete'), tone: 'danger', use: () => {
        this.closeLayer();
        this.menu(this.tr('deleteArchivedSession', { name: session.name }), [
          { id: 'cancel', label: this.tr('cancel'), use() {} },
          { id: 'confirm', label: this.tr('delete'), tone: 'danger', use: () => this.changeArchive('delete', session.id) },
        ], 'cancel');
      } },
      { id: 'read', label: this.tr('tuiArchiveRead'), use: async () => {
        const saved = await this.call('session.archive.show', { id: session.id }).then(readSession);
        const lines = saved.turns.flatMap((turn, index) => [String(index + 1) + ' · ' + this.tr('tuiCopyUser'), turn.input.text,
          ...turn.input.references.map(referenceLabel), ...turn.steps.flatMap(step => step.kind === 'supplement'
            ? [this.tr('tuiCopyUser'), step.input.text] : [step.text, ...step.tools.map(tool => tool.name + ' · ' + tool.state)])]);
        this.textDialog(saved.name, lines.join('\n').split('\n'));
      } },
    ], undefined, 'archive:' + session.id);
  }

  private async changeArchive(action: 'add' | 'restore' | 'delete', id: string): Promise<void> {
    await this.call('session.archive.' + action, { id });
    if (action !== 'restore' && this.preference.session === id) {
      delete this.preference.session;
      this.remember();
    }
    if (action === 'delete' && this.preference.positions?.[id]) {
      delete this.preference.positions[id];
      this.remember();
    }
    await this.refresh();
  }

  private chatModels(session?: Session) {
    const chosen = session ? session.model : this.preference.homeModels?.[this.draftKey()];
    if (!chosen) return composerModels(this.data, session);
    const provider = this.data.providers.find(item => item.id === chosen.providerId);
    if (!provider) return composerModels(this.data, session);
    const choices = providerModels(provider);
    const model = choices.find(item => item.id === chosen.modelId);
    return { provider, choices, selection: model ? withDefaultThinking(chosen, model) : undefined };
  }
  private async chooseModel(selection: ModelSelection) {
    const session = this.currentSession();
    if (session) {
      await this.call('model.use', { ...selection, provider: selection.providerId, scope: 'session', session: session.id });
      await this.refresh();
    } else {
      (this.preference.homeModels ??= {})[this.draftKey()] = selection;
      this.remember();
    }
  }
  private providerMenu(): void {
    const { provider } = this.chatModels(this.currentSession());
    const choices: Choice[] = this.data.providers.map(item => ({
      id: item.id, label: item.name, detail: item.id,
      use: () => {
        const models = providerModels(item);
        if (!models.length) { this.configureProvider(); return }
        if (models.length === 1) return this.chooseModel({ providerId: item.id, modelId: itemAt(models, 0).id });
        this.modelMenu(item.id);
        return undefined;
      },
    }));
    choices.push({ id: 'configure', label: this.tr('tuiNoProvider'), use: () => this.configureProvider() });
    this.menu(this.tr('tuiSessionProvider'), choices, provider?.id, 'provider', 'field');
  }
  private modelMenu(providerId?: string): void {
    const session = this.currentSession();
    const current = this.chatModels(session);
    const provider = providerId ? this.data.providers.find(item => item.id === providerId) : current.provider;
    const choices = provider ? providerModels(provider) : [];
    const selection = provider?.id === current.provider?.id ? current.selection : undefined;
    if (!provider || !choices.length) { this.providerMenu(); return }
    this.menu(this.tr('chooseModel'), choices.map(model => ({
      id: model.id, label: model.label, ...optionalField('detail', model.label === model.id ? undefined : model.id),
      use: async () => {
        await this.chooseModel({ providerId: provider.id, modelId: model.id });
        if (providerId) this.closeLayers();
      },
    })), selection?.modelId, 'model', 'typing');
  }
  private thinkingMenu(): void {
    const session = this.currentSession();
    const { choices, selection } = this.chatModels(session);
    const model = choices.find(choice => choice.id === selection?.modelId);
    if (!selection || !model) return;
    const options = thinkingChoices(model.thinking);
    const selected = Math.max(0, options.findIndex(option => option.thinking?.mode === selection.thinking?.mode
      && option.thinking?.level === selection.thinking?.level));
    this.menu(this.tr('thinkingOptions'), options.map((option, index) => ({
      id: 'thinking:' + index, label: option.label,
      use: () => this.chooseModel(omitUndefined({ ...selection, thinking: option.thinking })),
    })), 'thinking:' + selected, 'thinking');
  }
  private permissionMenu(): void {
    const session = this.currentSession();
    const current = composerPermission(this.draft(), session);
    this.menu(this.tr('permissionMode'), composerPermissions.map(([mode, label]) => ({
      id: mode, label: this.tr(label), use: () => {
        if (session) return this.call('session.permissionMode', { id: session.id, mode });
        this.setDraft(editDraft(this.draft(), { permissionMode: mode }));
        return undefined;
      },
    })), current, 'permission');
  }
  private configureProvider(): void { this.settings.providerId = undefined; this.settings.section = 'providers'; this.openPage('settings') }

  private questions(session = this.currentSession()) {
    if (!session) return;
    const key = this.data.tree + '/' + session.id;
    const forms = this.questionForms.get(key) ?? new QuestionForms();
    forms.sync(session);
    if (!forms.current) { this.questionForms.delete(key); return }
    this.questionForms.set(key, forms);
    return forms;
  }
  private openQuestions(): void {
    const forms = this.questions();
    if (!forms || this.activeLayer() || this.pendingReview()) return;
    this.completion.close(true);
    const layer = this.layer(this.tr('askUser'), () => []);
    layer.questions = new QuestionPanel(forms, this.tr, async (form, skip) => {
      if (this.activeLayer() !== layer || form !== forms.current) return;
      try { await this.call('question.answer', form.args(skip)) }
      finally { await this.refresh() }
    });
  }
  private pendingReview(session = this.currentSession()) {
    return approvalForSession(this.data, session);
  }
  private approval(): void {
    const source = this.pendingReview();
    if (!source) return;
    this.completion.close(true);
    if (this.editing?.composer || this.openingField === 'composer') this.resumeEditing = source.session.id;
    this.editing = undefined;
    const review = createApprovalReview(this.data, source, this.tr);
    const layer = this.layer(review.title, () => []);
    layer.approval = new ApprovalPanel(review, this.tr, async allow => {
      if (this.activeLayer() !== layer || this.pendingReview()?.id !== review.id) return;
      const { action, args } = review.resolve(allow);
      await this.call(action, args);
      await this.refresh();
    });
  }

  private async addReferences(items: ConversationReference[], selection?: { text: string; caret: number }): Promise<void> {
    if (!items.length || this.pending || this.pendingReview()) return;
    const { slot, session, workspace } = this.draftWrite();
    const tree = this.data.tree;
    const model = this.editing?.composer ? this.editing.model : undefined;
    const previous = model?.value;
    this.checkingReferences++;
    try {
      const validated = await this.call('reference.validate', { session, workspace, references: parseReferences(items) },
        AbortSignal.timeout(sendConfirmationMs)).then(readConversationReferences);
      if (this.data.tree !== tree || this.draftKey() !== slot || this.pending || this.pendingReview()) return;
      const draft = this.draft();
      const references = mergeReferences(draft.references, validated);
      for (const ref of validated) this.invalidTags.delete(referenceKey(ref));
      if (selection && model && this.editing?.model === model && model.value === previous) {
        model.value = selection.text;
        model.setCursor(selection.caret);
        this.setDraft(editDraft(draft, { text: selection.text, references }));
      } else this.setDraft(editDraft(draft, { references }));
    } finally { this.checkingReferences-- }
  }
  private async chooseReference(item?: ReferenceCandidate): Promise<void> {
    if (!this.editing?.composer || this.pending || this.pendingReview()) return;
    const picked = this.completion.take(item);
    if (!picked) return;
    if (picked.reference.kind === 'directive') {
      if (this.draft().queueEdit) { this.notify(this.tr('queueConflict'), 'danger'); return }
      this.editing.model.value = picked.text;
      this.editing.model.setCursor(picked.caret);
      const session = this.currentSession();
      if (session?.goal) {
        this.setDraft(editDraft(this.draft(), { text: picked.text, directive: undefined }));
        this.goalMenu(session);
      } else this.setDraft(editDraft(this.draft(), { text: picked.text, directive: picked.reference.directive, replace: undefined }));
      return;
    }
    await this.addReferences([picked.reference], picked);
  }
  private removeDirective(): void {
    this.setDraft(editDraft(this.draft(), { directive: undefined }));
  }
  private goalMenu(session: Session): void {
    const goal = session.goal;
    if (!goal) return;
    const change = (action: 'pause' | 'resume' | 'clear') => this.call('goal.' + action, { session: session.id, goalId: goal.id });
    const edit = () => {
      this.closeLayer();
      this.form({ title: this.tr('goalEdit'), submit: goal.status === 'paused' ? 'save' : 'goalSaveRun',
        fields: [{ id: 'text', label: this.tr('goal'), value: goal.objective, multiline: true }],
        save: values => this.call('goal.edit', { session: session.id, goalId: goal.id,
          revision: goal.revision ?? 0, text: values.text?.trim() }) });
    };
    this.menu(this.tr(goalStateLabel(session)), [
      ...(goal.status === 'active' ? [{ id: 'goal-pause', label: this.tr('goalPause'), use: () => change('pause') }] : []),
      ...(goal.status === 'paused' || goal.status === 'blocked' ? [{ id: 'goal-resume', label: this.tr('goalResume'), use: () => change('resume') }] : []),
      { id: 'goal-edit', label: this.tr('goalEdit'), use: edit },
      { id: 'goal-clear', label: this.tr('goalClear'), use: () => change('clear') },
    ], undefined, 'goal-controls');
  }
  private updateReferences(): void {
    const model = this.editing?.composer ? this.editing.model : undefined;
    if (!model || this.pending || this.pendingReview()) { this.completion.close(); return }
    const id = this.currentSession()?.id;
    this.completion.update(model.value, model.selection.start, model.selection.end, id ? { session: id } : { ...optionalField('workspace', this.home().workspace) });
  }
  private removeReferences(selected = 0): void {
    this.menu(this.tr('tuiRemoveReferences'), this.draft().references.map((ref, index) => ({
      id: 'reference:' + index, label: this.tr('removeAttachment', { name: tagName(ref, true) }),
      use: () => {
        const key = referenceKey(ref);
        this.invalidTags.delete(key);
        this.setDraft(editDraft(this.draft(), { references: this.draft().references.filter(item => referenceKey(item) !== key) }));
      },
    })), 'reference:' + selected, selected ? 'reference:' + selected : 'reference-summary');
  }
  private inputDetails(): void {
    const session = this.currentSession();
    const work = this.data.workspaces.find(item => item.id === (session?.workspaceId ?? this.home().workspace));
    const { selection } = this.chatModels(session);
    const draft = this.draft();
    const { turn } = composerContext(session, selection);
    const items = [
      this.tr('tuiSessionProvider') + ' · ' + (this.chatModels(session).provider?.name ?? this.tr('none')),
      this.tr('workspace') + ' · ' + (work?.name ?? this.tr('none')),
      this.tr('model') + ' · ' + (selection?.modelId ?? this.tr('chooseModel')),
      this.tr('permissionMode') + ' · ' + this.tr(permissionLabel(composerPermission(draft, session))),
      ...draft.references.map(ref => '↳ ' + referenceLabel(ref)),
      ...(turn?.estimate !== undefined ? [this.tr('inputEstimate') + ' · ' + turn.estimate] : []),
      ...(turn?.inputBudget !== undefined ? [this.tr('inputBudget') + ' · ' + turn.inputBudget] : []),
      ...(turn?.usage?.total !== undefined ? [this.tr('actualUsage', { count: turn.usage.total })] : []),
      ...(turn?.usageAttempts?.some(attempt => attempt.usage?.total === undefined)
        ? [this.tr('providerUnreported') + ' · ' + turn.usageAttempts.filter(attempt => attempt.usage?.total === undefined).length] : []),
    ];
    const prompt = this.systemPrompt();
    this.menu(this.tr('inputDetails'), [
      { id: 'show-system-prompt', label: (prompt.available ? this.tr('systemPrompt') : this.tr('tuiPromptUnavailable'))
        + ' · ' + prompt.name + (prompt.available ? ' ›' : ''), disabled: !prompt.available, use: () => this.showSystemPrompt() },
      ...textRows(items),
    ]);
  }
  private copyText(text: string): void {
    if (this.surface.copy(text)) this.notify(this.tr('tuiCopyRequested'));
    else this.textDialog(this.tr('copy'), text.split('\n'));
  }
  private copyChoices(session: Session): void {
    const choices: Choice[] = [];
    const add = (number: number, label: Label, value: string) => {
      if (!value) return;
      choices.push({ id: 'copy:' + choices.length, label: number + ' · ' + this.tr(label) + ' · ' + clean(value.slice(0, 70)).replace(/\s+/gu, ' '),
        use: () => this.copyText(value) });
    };
    for (const [index, turn] of [...session.turns.entries()].reverse()) {
      for (const step of [...turn.steps].reverse()) {
        if (step.kind === 'supplement') add(index + 1, 'tuiCopyUser', step.input.text);
        else {
          add(index + 1, 'tuiCopyReply', step.text);
          for (const code of step.text.matchAll(/^(?:```|~~~)[^\n]*\n([\s\S]*?)^(?:```|~~~)\s*$/gmu)) add(index + 1, 'tuiCopyCode', itemAt(code, 1));
        }
      }
      add(index + 1, 'tuiCopyUser', turn.input.text);
    }
    this.menu(this.tr('copy'), choices, undefined, undefined, 'field');
  }
  private savedApprovals(session: Session) {
    const rules = this.data.approvals.filter(rule => rule.scope === 'session' ? rule.sessionId === session.id
      : session.workspaceId && rule.workspaceId === session.workspaceId);
    if (!rules.length) { this.notify(this.tr('approvalsNone')); return }
    this.menu(this.tr('approvals'), rules.map(rule => {
      const title = [this.tr(rule.scope === 'session' ? 'approvalScopeSession' : 'approvalScopeWorkspace'),
        rule.tool, approvalTargetLabel(rule.target)].join(' · ');
      return { id: rule.id, label: title, use: () => this.menu(title, [
        { id: 'cancel', label: this.tr('cancel'), use() {} },
        { id: 'revoke', label: this.tr('revokeApproval'), tone: 'danger', use: async () => {
          await this.call('approval.revoke', { id: rule.id, sessionId: rule.scope === 'session' ? session.id : undefined });
          await this.refresh();
          this.closeLayers();
        } },
      ], 'cancel') };
    }));
  }
  private editLast(session: Session) {
    const draft = this.draft();
    if (draft.replace) {
      this.setDraft(newDraft());
    } else {
      if (draft.text || draft.references.length || draft.directive || draft.submission || draft.pendingRequestId) {
        this.notify(this.tr('tuiDraftExists'), 'warning');
        return;
      }
      const turn = session.turns.findLast(item => item.input.source.kind === 'user');
      if (!turn) return;
      if (turn.input.directive === 'goal') { this.goalMenu(session); return }
      this.setDraft({ text: turn.input.text, references: parseReferences(turn.input.references),
        replace: { turnId: turn.id, requestId: turn.input.requestId } });
    }
    this.draftEditors.delete(session.id);
    this.editing = undefined;
    this.openingField = 'composer';
  }
  private chatActions(session?: Session): Choice[] {
    const draft = this.draft();
    const { turnId, menu, disabled, busy, stopLabel } = this.composerState(session);
    const actions: Choice[] = [];
    if (turnId && menu.includes('steer') && !disabled) {
      const send = (mode: SendMode) => this.composerState().turnId === turnId ? this.send(mode) : undefined;
      actions.push({ id: 'queue-send', label: this.tr('queueMessage'), use: () => send('send') },
        { id: 'steer', label: this.tr('steer'), use: () => send('steer') });
    }
    if (turnId && !busy) actions.push({ id: 'stop', label: this.tr(stopLabel), use: () => this.stop(turnId) });
    if (session) {
      const last = session.turns.findLast(item => item.input.source.kind === 'user');
      const queueEdit = draft.queueEdit;
      if (queueEdit) {
        actions.push({ id: 'cancel-edit', label: this.tr('tuiCancelEdit'), use: () => this.restoreEditor(queueEdit.previous) },
          { id: 'keep-edit', label: this.tr('queueDraft'), use: () => this.restoreEditor(keepQueueEdit(draft)) });
      } else if (draft.replace || last && last.input.directive !== 'goal') {
        actions.push({ id: 'edit', label: this.tr(draft.replace ? 'tuiCancelEdit' : 'tuiEditLast'), use: () => this.editLast(session) });
      }
      if (session.turns.length) actions.push({ id: 'copy', label: this.tr('copy'), use: () => this.copyChoices(session) });
      actions.push({ id: 'queue', label: 'F9 ' + this.tr('tuiQueue'), use: () => this.queueMenu() });
      if (pendingQuestions(session).length) actions.push({ id: 'question', label: this.tr('askUser'), use: () => this.openQuestions() });
      const [request] = sessionInputs(this.data, session);
      if (request) actions.push({ id: 'input', label: this.tr('tuiToolInput'), use: () => showToolInput(this, request) });
      actions.push({ id: 'approval', label: this.tr('approvals'), use: () => this.savedApprovals(session) });
    }
    if (!draft.replace && !draft.submission && !draft.queueEdit && !session?.parentId) {
      actions.push({ id: 'goal', label: this.tr('goal'), use: () => {
        if (session?.goal) this.goalMenu(session);
        else { this.setDraft(omitUndefined({ ...draft, directive: draft.directive ? undefined : 'goal' as const })); this.openingField = 'composer' }
      } });
    }
    actions.push(
      { id: 'provider', label: this.tr('tuiSessionProvider'), use: () => this.providerMenu() },
      { id: 'model', label: this.tr('chooseModel'), use: () => this.modelMenu() },
      { id: 'permission', label: this.tr('permissionMode'), use: () => this.permissionMenu() },
      { id: 'sysprompt', label: this.tr('systemPrompt'), use: () => session ? this.showSystemPrompt() : this.chooseSystemPrompt() },
    );
    return actions;
  }
  private alternatives(): void {
    this.menu(this.tr('moreActions'), this.chatActions(this.currentSession()), undefined, 'alternatives');
  }

  private horizontal(region: PageRegion): void {
    this.menu('H ' + (region.pages.h + 1) + '/' + region.horizontal, [
      { id: 'previous', label: '-', disabled: region.pages.h <= 0, use: () => this.turnPage(region, -1, true) },
      { id: 'next', label: '+', disabled: region.pages.h >= region.horizontal - 1, use: () => this.turnPage(region, 1, true) },
      { id: 'jump', label: this.tr('choosePage'), use: () => this.ask('H 1–' + region.horizontal, value => {
        const page = Number(value);
        if (!Number.isInteger(page) || page < 1 || page > region.horizontal) throw new Error(this.tr('choosePage'));
        region.pages.h = page - 1;
        this.remember();
      }, String(region.pages.h + 1)) },
    ]);
  }
  private turnPage(region: PageRegion, delta: number, horizontal = false, moveFocus = true): void {
    const key = horizontal ? 'h' : 'v';
    const count = horizontal ? region.horizontal : region.vertical;
    const next = Math.max(0, Math.min(count - 1, region.pages[key] + delta));
    if (next === region.pages[key]) return;
    if (!horizontal && moveFocus && !this.editing) this.pageFocus = region.id;
    region.pages[key] = next;
    if (!horizontal && region.id.startsWith('timeline:')) {
      region.pages.follow = next === count - 1;
      if ('anchor' in region.pages) delete region.pages.anchor;
    }
    if (region.field && !horizontal) region.pages.follow = false;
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
    if (this.pendingReview()) { this.approval(); return }
    this.editing = { id: 'composer', model: this.composerEditor(), multiline: true, composer: true,
      change: text => this.setDraft(editDraft(this.draft(), { text })) };
    this.nav('conversation').focus('composer');
  }
  private composerEditor(): TuiTextEditor {
    const key = this.draftKey();
    const text = this.draft().text;
    let model = this.draftEditors.get(key);
    if (!model) { model = this.surface.editor(text); this.draftEditors.set(key, model) }
    if (model.value !== text) {
      model.value = text;
      model.setCursor(model.cursor);
    }
    return model;
  }

  private accountState() { return this.ssh?.state.target ? this.localAccount : this.data.account }
  private async accountAction(action: 'login' | 'cancel' | 'logout') {
    const local = this.accountClient;
    if (!local) throw new Error(this.tr('accountUnavailable'));
    const next = await local.call('account.' + action, {}, this.lifetime.signal).then(readAccountStatus);
    if (this.ssh?.state.target) this.localAccount = next;
    else await this.refresh();
    if (action !== 'login') return;
    this.layer(this.tr('accountLogin'), () => {
      const state = this.accountState() ?? next;
      const auth = state.authorization;
      if (!auth || state.state !== 'authorizing') return textRows([state.profile?.name ?? this.tr(
        state.issue === 'policy' ? 'accountPolicyRequired' :
        state.issue === 'denied' ? 'accountDenied' : state.issue === 'expired' ? 'accountExpired' :
          state.issue === 'cancelled' ? 'accountCancelled' : 'accountUnavailable')]);
      const link = accountPage(auth.url, state.website, '/activate').href;
      const methods = accountMethods(auth.methods, key => this.tr(key), auth.passwordLogin);
      const policies = accountPolicyLinks(state.website, this.language()).map(({ label, url }) => this.tr(label) + '  ' + url);
      return [...textRows([methods, this.tr('accountCheckCode'), link, this.tr('accountCode') + '  ' + auth.code, ...policies].filter(Boolean)),
        { id: 'copy-link', label: this.tr('accountCopyLink'), close: false, use: () => this.copyText(link) },
        { id: 'cancel', label: this.tr('accountCancel'), use: () => this.accountAction('cancel') }];
    });
  }
  private signOut() {
    this.menu(this.tr('accountLogout') + ' · ' + (this.accountState()?.profile?.name ?? ''), [
      { id: 'cancel', label: this.tr('cancel'), use() {} },
      { id: 'logout', label: this.tr('accountLogout'), tone: 'danger', use: () => this.accountAction('logout') },
    ], 'cancel');
  }
  private async runtimeStatus() {
    const info = await this.call('runtime.status').then(reader(shape({ pid: finite, version: text, mode: optional(text), directory: optional(text) })));
    const target = this.ssh?.state.target;
    const host = target ? this.tr('runtimeRemote', { host: target.host }) : this.ssh ? this.tr('runtimeLocal') : 'Mokrew';
    const account = this.accountState();
    this.textDialog(this.tr('tuiRuntime'), [host, 'Mokrew ' + info.version + ' · PID ' + info.pid, info.mode ?? '', info.directory ?? '',
      this.tr('account') + ' · ' + (account?.profile?.name ?? this.tr('accountSignedOut')),
      account?.profile ? this.tr('accountSecurity') + '  ' + accountSecurityUrl(account.website, this.language()) : ''].filter(Boolean));
  }
  runtimeChoices(): Choice[] {
    const state = this.accountState();
    const choices: Choice[] = [
      { id: 'status', label: this.tr('tuiRuntime') + (this.ssh?.state.target ? ' · ' + this.ssh.state.target.host : ''), use: () => this.runtimeStatus() },
    ];
    if (this.accountClient) {
      if (state?.profile) choices.push({ id: 'logout', label: this.tr('accountLogout') + ' · ' + state.profile.name, use: () => this.signOut() });
      else choices.push({ id: 'login', label: this.tr(state?.issue === 'policy' ? 'accountPolicyRequired'
        : state?.authorization ? 'accountWaiting' : 'accountLogin'), use: () => this.accountAction('login') });
    }
    if (this.ssh) {
      choices.push({ id: 'connect', label: this.tr('sshConnect'), use: () => this.commandPanel('connect ') });
      if (this.ssh.state.target) choices.push({ id: 'disconnect', label: this.tr('sshDisconnect'),
        use: () => this.switchRuntime?.({ action: 'disconnect' }) });
    }
    return choices;
  }
  private searchSessions() {
    this.menu(this.tr('tuiSwitch'), this.data.sessions.filter(item => !item.archive).map(session => ({
      id: session.id, label: session.name, ...optionalField('detail', this.data.workspaces.find(item => item.id === session.workspaceId)?.name),
      use: () => this.openSession(session.id),
    })), this.preference.session, undefined, 'field');
  }
  private commandActions(): Choice[] {
    const session = this.currentSession();
    const actions: Choice[] = [
      { id: 'new', label: this.tr('newSession'), use: () => this.newSession() },
      { id: 'switch', label: this.tr('tuiSwitch'), use: () => this.searchSessions() },
      { id: 'search', label: this.tr('search'), use: () => this.searchSessions() },
      { id: 'workspace', label: this.tr('chooseWorkspace'), use: () => this.chooseWorkspace(workspace => this.newSession(workspace.id)) },
      { id: 'settings', label: this.tr('settings'), use: () => this.openPage('settings') },
      { id: 'archive', label: this.tr('archive'), use: () => this.openPage('archive') },
      { id: 'tree', label: this.tr('sessionTree'), use: () => this.openPage('tree') },
      ...this.runtimeChoices().filter(item => !['connect', 'disconnect'].includes(item.id)),
    ];
    if (this.preference.page === 'conversation') actions.push(...this.chatActions(session));
    else actions.push({ id: 'provider', label: this.tr('modelProviders'), use: () => this.configureProvider() });
    return actions;
  }

  private commandChoices(value: string): CommandCandidate[] {
    const text = value.trimStart();
    const hostInput = /^connect\s+(.*)$/iu.exec(text);
    if (hostInput && this.ssh) {
      const prefix = itemAt(hostInput, 1).trim().toLowerCase();
      return this.ssh.state.hosts.filter(host => host.toLowerCase().startsWith(prefix))
        .map(host => ({ value: 'connect ' + host, label: host }));
    }
    const commands: CommandCandidate[] = this.commandActions().map(action => ({ value: action.id, label: action.id, detail: action.label }));
    commands.push({ value: 'quit', label: 'quit', detail: this.tr('quitTui') });
    if (this.ssh) commands.unshift({ value: 'connect ', label: 'connect', detail: this.tr('sshConnect') });
    if (this.ssh?.state.target) commands.splice(1, 0, { value: 'disconnect', label: 'disconnect', detail: this.tr('sshDisconnect') });
    return commands.filter(command => command.value.startsWith(text.toLowerCase()) || command.detail?.toLowerCase().includes(text.toLowerCase()));
  }

  private commandPanel(initial = ''): void {
    this.completion.close(true);
    const command: CommandPalette = { editor: this.surface.editor(initial), selection: new PanelSelection() };
    const layer = this.layer(this.tr('tuiCommands'), () => this.commandChoices(command.editor.value).map(choice => ({
      id: choice.value, label: choice.label, ...optionalField('detail', choice.detail), close: false, use: () => this.completeCommand(command, choice.value),
    })));
    layer.command = command;
    const ssh = this.ssh;
    if (ssh) void ssh.client.call('runtime.ssh.status').then(readRuntimeConnection).then(state => {
      if (ssh !== this.ssh) return;
      ssh.state = state;
      if (!this.stopped) this.surface.repaint();
    }).catch(() => {});
  }

  private completeCommand(command: CommandPalette, value: string): void {
    command.editor.value = value;
    command.editor.setCursor(value.length);
    command.selection.id = undefined;
    delete command.error;
  }

  private async command(palette: CommandPalette, candidate?: string): Promise<void> {
    const value = palette.editor.value;
    const input = value.trim() || candidate?.trim();
    if (!input) return;
    const name = input.toLowerCase();
    if (name === 'quit') { this.closeLayer(); this.exit?.(); return }
    if (name === 'disconnect' && this.ssh?.state.target) {
      this.closeLayer();
      this.switchRuntime?.({ action: 'disconnect' });
      return;
    }
    if (name === 'connect' && this.ssh) {
      if (/\s$/u.test(value) && candidate?.startsWith('connect ') && candidate.length > 8) {
        this.closeLayer();
        this.connectHost(candidate.slice(8));
      } else this.completeCommand(palette, 'connect ');
      return;
    }
    if (/^connect\s+/u.test(name) && this.ssh) {
      this.closeLayer();
      this.connectHost(input.slice(8).trim());
      return;
    }
    const actions = this.commandActions();
    const action = actions.find(item => item.id === name) ?? actions.find(item => item.id === candidate);
    if (action) {
      this.closeLayer();
      await action.use();
      return;
    }
    if (candidate?.trim() === 'connect') { this.completeCommand(palette, 'connect '); return }
    palette.error = this.tr('tuiUnknownCommand');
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
    if (!this.ssh) return;
    const client = this.ssh.client;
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
        let state = await client.call('runtime.ssh.connect', { host }).then(readRuntimeConnection);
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
          state = await client.call('runtime.ssh.status', {}, this.lifetime.signal).then(readRuntimeConnection);
        }
      } catch (error) {
        if (stillOpen()) { this.closeLayers(); this.notify(errorText(error), 'danger'); this.surface.repaint() }
      } finally {
        if (id && !ready) await client.call('runtime.ssh.cancel', { id }, AbortSignal.timeout(1000)).catch(() => {});
      }
    })();
  }

  private async input(event: TuiInput): Promise<void> {
    const view = this.view;
    if (!view) return;
    const layer = this.activeLayer();
    if (event.kind === 'key' && (event.name === 'f2' || !layer && !this.editing && (event.text === '`' || event.text === '~'))) {
      this.pageMenu();
      return;
    }
    if (event.kind === 'mouse') { await this.pointer(view, event); return }

    if (event.kind === 'key' && event.name === 'escape') {
      if (layer?.approval) {
        this.openPage('tree');
        this.openingField = 'tree:' + this.preference.session;
      } else if (layer && this.editing?.id.startsWith(layer.id + ':')) this.editing = undefined;
      else if (layer) this.closeLayer();
      else if (this.completion.trigger) this.completion.close(true);
      else if (this.editing?.composer && this.expandedInput.delete(this.draftKey())) this.openingField = 'composer';
      else if (this.editing) {
        const edit = this.editing.composer && this.draft().queueEdit;
        if (edit) this.restoreEditor(edit.previous);
        else this.editing = undefined;
      }
      else if (this.preference.page !== 'tree') this.openPage('tree');
      return;
    }
    if (layer?.command) { await this.commandInput(layer, event, view); return }
    if (layer?.dropdown) { await this.dropdownInput(layer, event, view); return }
    if (layer?.questions?.edit(event, view)) return;
    if (!layer && event.kind === 'key' && this.preference.page === 'conversation') {
      if (event.name === 'f3') { this.completion.close(true); this.turnActionMenu(); return }
      if (event.name === 'f10' && this.editing?.composer) { this.completion.close(true); this.alternatives(); return }
      if (event.name === 'f8') { this.completion.close(true); await this.send('steer'); return }
      if (event.name === 'f9') { this.completion.close(true); this.queueMenu(); return }
      if (event.name === 'f7') { this.openQuestions(); return }
      if (event.name === 'f4' || event.name === 'f5') {
        this.completion.close(true);
        if (event.name === 'f4') this.modelMenu();
        else if (this.pendingReview()) this.approval();
        else this.permissionMenu();
        return;
      }
      if (this.editing?.composer && await this.referenceInput(event)) return;
    }
    const editing = this.editing && (!layer && this.editing.composer || layer && this.editing.id.startsWith(layer.id + ':'))
      ? this.editing : undefined;
    const paging = event.kind === 'key' ? pageKey(event) : undefined;
    if (paging) {
      const focused = view.regionForFocus();
      const reading = !layer && view.defaultRegion?.id.startsWith('timeline:') ? view.defaultRegion : undefined;
      const emptyDraft = editing?.composer && !editing.model.value && !this.draft().references.length;
      if (reading && (!editing || paging.horizontal || (paging.symbol
        ? emptyDraft && reading.vertical > 1 : (focused?.vertical ?? 1) <= 1))) {
        this.turnPage(reading, paging.step, paging.horizontal);
        return;
      }
      if (!paging.symbol || !editing || paging.horizontal) {
        const region = focused ?? view.defaultRegion;
        if (region) this.turnPage(region, paging.step, paging.horizontal);
        return;
      }
    }
    if (!layer && event.kind === 'key' && event.name === 'f6') {
      this.cycleRegion(view, event.shift ? -1 : 1);
      return;
    }
    if (event.kind === 'key' && event.name === 'tab') {
      this.editing = layer && this.editing?.composer ? this.editing : undefined;
      this.completion.close(true);
      const nav = this.nav(this.scope());
      const next = event.shift ? nav.focusPrevious() : nav.focusNext();
      if (!layer && next === 'composer') this.startEditing();
      return;
    }
    if (editing) {
      if (event.kind === 'key' && event.name === 'enter' && !event.alt && !event.shift && !event.meta && event.sequence !== '\n') {
        if (editing.composer) await this.send();
        else this.editing = undefined;
        return;
      }
      const before = editing.model.value;
      const value = event.kind === 'paste' ? { ...event, text: clean(event.text.replace(/\r\n|\r/gu, '\n')).replaceAll('\t', '    ') } : event;
      if (editing.model.edit(value, editing.multiline, view.fieldAt(editing.id)?.width)) {
        if (editing.model.value !== before) editing.change(editing.model.value);
        this.pageState(editing.composer ? 'input:' + this.draftKey() : editing.id).follow = true;
        if (editing.composer) this.updateReferences();
      }
      return;
    }
    if (event.kind !== 'key') return;
    if (!layer && event.text === ':' && !event.ctrl && !event.alt && !event.meta) { this.commandPanel(); return }
    const nav = this.nav(this.scope());
    if (event.name === 'f10' && !layer) {
      const row = this.tree().find(item => 'tree:' + item.key === nav.activeId);
      if (row && this.preference.page === 'tree') this.treeActions(row, true);
      else if (this.preference.page === 'conversation') this.alternatives();
      return;
    }
    if (!layer && event.text === 'n') { this.newSession(); return }
    if (!layer && event.text === 'i' && this.preference.page === 'conversation') { this.startEditing(); return }
    if (direction(event.name)) {
      const previous = nav.activeId;
      if (nav.direction(event.name) === previous && (event.name === 'up' || event.name === 'down')) {
        const region = view.regionForFocus();
        if (region) this.turnPage(region, event.name === 'down' ? 1 : -1);
      }
      return;
    }
    if (!layer && this.preference.page === 'tree') {
      if (event.text === '/') { this.searchSessions(); return }
      if (event.name === 'enter') {
        const row = this.tree().find(item => 'tree:' + item.key === nav.activeId);
        if (row?.kind === 'session') { await this.openSession(row.session.id); return }
      }
    }
    if (event.name === 'enter') await this.activate(view.focused);
  }

  private cycleRegion(view: View, delta: number): void {
    const regions = view.regions.filter(region => view.firstInRegion(region.id)).map(region => region.id);
    if (view.region('composer')) regions.push('actions');
    regions.push('page-menu');
    const current = view.regionForFocus()?.id ?? (view.focusId === 'page-menu' ? 'page-menu' : 'actions');
    const next = regions[(Math.max(-1, regions.indexOf(current)) + delta + regions.length) % regions.length];
    this.editing = undefined;
    this.completion.close(true);
    if (next === 'composer') this.startEditing();
    else if (next === 'page-menu') this.openingField = next;
    else if (next === 'actions') this.openingField = view.anchor('model') ? 'model' : 'composer-more';
    else this.pageFocus = next;
  }

  private async commandInput(layer: Layer, event: Exclude<TuiInput, { kind: 'mouse' }>, view: View): Promise<void> {
    const palette = layer.command;
    if (!palette) return;
    const { editor, selection } = palette;
    const choices = layer.rows();
    const region = view.region(layer.id);
    if (event.kind === 'key') {
      if (event.name === 'up' || event.name === 'down') {
        selection.move(choices, event.name === 'down' ? 1 : -1);
        return;
      }
      const selected = selection.selected(choices);
      if (event.name === 'tab') { if (selected) this.completeCommand(palette, selected.id); return }
      if (event.name === 'enter') { await this.command(palette, selected?.id); return }
      const page = pageKey(event);
      if (page) {
        const hostArgument = /^\s*connect\s/iu.test(editor.value);
        const editsHost = page.symbol && !event.alt && event.text && hostArgument
          && ((region?.vertical ?? 1) <= 1 || this.commandChoices(withInsertion(editor, event.text)).length);
        if (!editsHost) { selection.turn(this.surface, choices, region?.area.height ?? 1, page.step); return }
      }
    }
    const input = event.kind === 'paste' ? { ...event, text: clean(event.text) } : event;
    const previous = editor.value;
    if (editor.edit(input, false) && editor.value !== previous) {
      selection.id = undefined;
      delete palette.error;
    }
  }

  private async dropdownInput(layer: Layer, event: Exclude<TuiInput, { kind: 'mouse' }>, view: View): Promise<void> {
    const dropdown = layer.dropdown;
    if (!dropdown) return;
    const { selection } = dropdown;
    const filter = dropdown.filter?.editor;
    const choices = layer.rows();
    const region = view.region(layer.id);
    if (event.kind === 'key') {
      if (event.name === 'up' || event.name === 'down' || event.name === 'tab') {
        selection.move(choices, event.name === 'up' || event.name === 'tab' && event.shift ? -1 : 1, true);
        return;
      }
      if (event.name === 'enter') { await this.activate(selection.selected(choices)); return }
      const page = pageKey(event);
      if (page) {
        const editsFilter = page.symbol && !event.alt && event.text && filter?.value
          && ((region?.vertical ?? 1) <= 1 || this.dropdownChoices(dropdown, withInsertion(filter, event.text)).length);
        if (!editsFilter) { selection.turn(this.surface, choices, region?.area.height ?? 1, page.step); return }
      }
    }
    if (!filter) return;
    const input = event.kind === 'paste' ? { ...event, text: clean(event.text) } : event;
    const previous = filter.value;
    if (filter.edit(input, false) && filter.value !== previous) selection.id = filter.value.trim() ? undefined : dropdown.current;
  }

  private async referenceInput(event: Extract<TuiInput, { kind: 'key' }>): Promise<boolean> {
    if (!this.completion.trigger || event.shift || event.alt || event.meta) return false;
    if (event.ctrl) {
      if (event.name !== 'g' || !this.completion.canSwitchScope) return false;
      this.completion.toggleScope();
      return true;
    }
    const direction = event.name.endsWith('down') ? 1 : -1;
    if (event.name === 'up' || event.name === 'down') this.completion.move(direction);
    else if (event.name === 'pagedown' || event.name === 'pageup') this.completion.move(direction * (this.referenceView?.defaultRegion?.area.height ?? 1));
    else if (event.name === 'enter' && event.sequence !== '\n' || event.name === 'tab' && this.completion.items.length) await this.chooseReference();
    else return false;
    return true;
  }

  private async pointer(view: View, event: Extract<TuiInput, { kind: 'mouse' }>): Promise<void> {
    const { x, y, button } = event;
    const layer = this.activeLayer();
    const reference = !layer && this.referenceView?.contains(x, y) ? this.referenceView : undefined;
    const surface = reference ?? view;
    const region = surface.regionAt(x, y);
    const pager = !(button & (3 | 32 | 64)) ? surface.pageAt(x, y) : undefined;
    if (button & 64 || pager) {
      const step = pager?.step ?? (button & 1 ? 1 : -1);
      const selection = layer?.command?.selection ?? layer?.dropdown?.selection;
      if (reference && region) this.completion.move(step * region.area.height);
      else if (layer && selection && view.contains(x, y)) selection.turn(this.surface, layer.rows(), view.region(layer.id)?.area.height ?? 1, step);
      else if (pager) this.turnPage(pager.region, step, false, false);
      else if (region) this.turnPage(region, step, Boolean(button & 4 || button & 2), false);
      return;
    }
    if (reference) { if (!(button & 32)) await reference.hit(x, y)?.use(); return }
    if (layer && !view.contains(x, y)) { if (!layer.approval && !(button & 32)) this.closeLayer(); return }
    const hit = view.hit(x, y);
    if (!hit) {
      if (button === 0 && !layer && region?.id.startsWith('timeline:')) {
        this.editing = undefined;
        this.completion.close(true);
        this.pageFocus = region.id;
      }
      return;
    }
    const field = view.fieldAt(hit.id);
    if (field) {
      if (hit.id === 'composer' && !this.editing?.composer) this.startEditing();
      const model = layer?.questions?.editor ?? layer?.command?.editor ?? layer?.dropdown?.filter?.editor ?? this.editing?.model;
      if (model && (button & 3) === 0) {
        model.setCursor(field.offset(x, y), Boolean(button & (32 | 4)));
        if (!layer) this.updateReferences();
        view.focus(hit.id);
      }
      return;
    }
    if (button & 32) return;
    if (!layer && hit.id === 'primary') {
      const target = view.anchor(hit.id);
      if (!target) return;
      if ((button & 3) === 2 || x >= target.x + target.width - 3 && this.composerState().menu.length) {
        this.completion.close(true);
        this.turnActionMenu();
        return;
      }
    }
    if (!layer) { this.editing = undefined; this.completion.close(true) }
    if (layer && this.editing?.id.startsWith(layer.id + ':')) this.editing = undefined;
    view.focus(hit.id);
    if ((button & 3) === 2 && !layer && this.preference.page === 'tree') {
      const row = this.tree().find(item => 'tree:' + item.key === hit.id);
      if (row) { this.treeActions(row, true); return }
    }
    await this.activate(hit);
  }

  private treeView(view: View, area: TuiRect): void {
    const actions: Choice[] = [
      { id: 'tree:new', label: this.tr('newSession'), use: () => this.newSession() },
      { id: 'tree:search', label: this.tr('search') + ' /', use: () => this.searchSessions() },
      { id: 'tree:workspace', label: this.tr('chooseWorkspace'), use: () => this.chooseWorkspace(async workspace => {
        await this.call('workspace.select', { id: workspace.id });
        this.preference.workspace = workspace.id;
        const index = this.tree().findIndex(item => item.kind === 'workspace' && item.workspace?.id === workspace.id);
        if (index >= 0) {
          const region = this.view?.defaultRegion;
          if (region) region.pages.v = Math.floor(index / Math.max(1, region.area.height));
          this.openingField = 'tree:workspace:' + workspace.id;
        }
      }, undefined, 'tree:workspace') },
      { id: 'tree:add', label: this.tr('addWorkspace'), use: () => this.ask(this.tr('path'), async path => {
        const workspace = await this.call('workspace.add', { path }).then(readWorkspace);
        this.newSession(workspace.id);
      }) },
      { id: 'tree:archive', label: this.tr('archive'), use: () => this.openPage('archive') },
    ];
    const toolbar = this.rowCount(view, area.width, actions) > 1 ? [itemAt(actions, 0),
      { id: 'tree:more', label: this.tr('more') + ' ▾', use: () => this.menu(this.tr('more'), actions.slice(1), undefined, 'tree:more') }]
      : actions;
    const bodyY = view.buttons(area, toolbar);
    const y = bodyY + Number(area.height > 2);
    this.renderTree(view, { ...area, y, height: Math.max(1, area.y + area.height - y) }, 'tree');
  }

  private renderTree(view: View, area: TuiRect, page: TreePage): void {
    const folds = this.treeFolds(page);
    const archiveClock = page === 'archive' ? new Intl.DateTimeFormat(this.language(), {
      year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
    }) : undefined;
    const rows = this.tree(page).map((row): Choice => {
      const id = page + ':' + row.key;
      if (row.kind === 'workspace') return {
        id, label: (folds.includes(row.key) ? '▸ ' : '▾ ') + (row.workspace?.name ?? this.tr('unassignedWorkspace')),
        use: () => this.fold(page, row),
      };
      const indent = '  '.repeat(row.depth);
      if (archiveClock) {
        const at = Date.parse(row.session.archive?.at ?? '');
        const time = Number.isFinite(at) ? ' · ' + archiveClock.format(at) : '';
        return { id, label: indent + row.session.name + time, use: () => this.archiveActions(row.session) };
      }
      const turn = activeTurn(row.session);
      const selected = this.preference.session === row.session.id ? '• ' : '  ';
      const status = turn ? ' · ' + this.tr(this.pendingReview(row.session) ? 'approvalWaiting' : turn.status === 'stopping' ? 'stopping' : 'running') : '';
      const questions = pendingQuestions(row.session).length;
      const hint = [questions ? this.tr('askUser') + ' ' + questions : '',
        row.session.queue.length ? this.tr('queued') + ' ' + row.session.queue.length : '',
        sessionInputs(this.data, row.session).length ? this.tr('tuiToolInput') : '',
        row.session.goal ? this.tr(goalStateLabel(row.session)) : ''].filter(Boolean).map(text => ' · ' + text).join('');
      return { id, label: indent + selected + row.session.name + status + hint, use: () => this.treeActions(row) };
    });
    if (page === 'archive' && !rows.length) view.text(area.x, area.y, this.tr('archiveEmpty'), area.width, 'muted');
    view.list(page, area, rows, this.pageState(page), '', region => this.horizontal(region));
  }

  private composerChoices(session: Session | undefined): Choice[] {
    const draft = this.draft();
    const { provider, selection, choices } = this.chatModels(session);
    const model = choices.find(item => item.id === selection?.modelId);
    const thinking = model && thinkingChoices(model.thinking);
    const current = thinking?.find(item => item.thinking && (item.thinking.level
      ? item.thinking.level === selection?.thinking?.level : item.thinking.mode === selection?.thinking?.mode)) ?? thinking?.[0];
    const result = this.composerState(session, selection);
    if (result.action !== 'steer') this.steerTurnId = undefined;
    const { menuOnly } = result;
    const waiting = Boolean(this.pendingReview(session));
    const { ratio } = composerContext(session, selection);
    const context = ratio === undefined ? '' : ' · ' + (ratio && ratio < .01 ? '<1%' : Math.round(ratio * 100) + '%');
    const key = this.draftKey();
    const expanded = this.expandedInput.has(key);
    const permission = permissionLabel(composerPermission(draft, session));
    return [
      ...(this.data.providers.length > 1 ? [{ id: 'provider', label: (provider?.name ?? this.tr('tuiSessionProvider')) + ' ▾',
        use: () => this.providerMenu() }] : []),
      { id: 'model', label: (model?.label ?? this.tr('chooseModel')) + ' ▾', use: () => this.modelMenu() },
      ...(current ? [{ id: 'thinking', label: current.label + ((thinking?.length ?? 0) > 1 ? ' ▾' : ''),
        use: () => this.thinkingMenu(), disabled: (thinking?.length ?? 0) < 2 }] : []),
      { id: 'permission', label: this.tr(permission) + ' ▾', use: () => this.permissionMenu() },
      { id: 'details', label: this.tr('inputDetails') + context, use: () => this.inputDetails() },
      { id: 'longform', label: this.tr(expanded ? 'collapse' : 'longForm'), disabled: waiting,
        use: () => { if (expanded) this.expandedInput.delete(key); else this.expandedInput.add(key); this.openingField = 'composer' } },
      { id: 'primary', label: this.tr(menuOnly ? 'turnActions' : composerActionLabels[result.action]) + (result.menu.length ? ' ▾' : ''),
        disabled: result.disabled && !menuOnly,
        use: () => menuOnly ? this.turnActionMenu() : result.action === 'stop' ? this.stop(result.turnId) : this.send() },
      ...(resumableTurn(session) ? [{ id: 'resume', label: this.tr('resumeGeneration'), disabled: Boolean(this.pending),
        use: () => this.retryGeneration() }] : []),
    ];
  }
  private rowCount(view: View, width: number, choices: readonly Choice[]): number {
    let rows = 1;
    let columns = 0;
    for (const choice of choices) {
      const size = Math.min(width, view.surface.textWidth(' ' + choice.label + ' '));
      if (columns && columns + size > width) { columns = 0; rows++ }
      columns += size + 1;
    }
    return rows;
  }

  private activityTimer: ReturnType<typeof setTimeout> | undefined;

  private activity(session?: Session): string {
    if (!session) return '';
    const turn = activeTurn(session);
    const label = turn ? turnActivity(turn, this.data.streams[session.id], this.tr)
      : checkingGoal(session) ? this.tr('executionCheck')
      : session.queue.length && !session.queuePaused || session.replacement ? this.tr('executionQueue') : '';
    if (!label) return '';
    // Repaint only while the visible conversation has work in flight.
    if (!this.activityTimer) {
      this.activityTimer = setTimeout(() => {
        this.activityTimer = undefined;
        if (!this.stopped) this.surface.repaint();
      }, 1000);
    }
    return ['… ' + label, executionElapsed(turn?.startedAt, undefined, this.tr)].filter(Boolean).join(' · ');
  }

  private conversation(view: View, area: TuiRect): void {
    const session = this.currentSession();
    const waiting = Boolean(this.pendingReview(session));
    const draft = this.draft();
    const expanded = this.expandedInput.has(this.draftKey()) && !waiting;
    const scopeRows = session ? 0 : area.height >= 6 ? 2 : 1;
    const references = draft.references.length > 0 && area.height >= 7;
    const directive = draft.directive === 'goal' && area.height >= 5;
    const goal = session?.goal;
    const goalVisible = Boolean(goal && area.height >= 5);
    const items = session ? pendingMessages(session) : [];
    const queued = items.filter(item => item.kind === 'queued');
    const showQueue = Boolean(items.length || session?.queuePaused) && area.height >= 7;
    const questions = !waiting && area.height >= 7 ? this.questions(session) : undefined;
    const [toolInput] = !waiting && area.height >= 7 ? sessionInputs(this.data, session) : [];
    const questionRows = Number(Boolean(questions)) + Number(Boolean(toolInput));
    const edit = area.height >= 5 ? draft.queueEdit : undefined;
    const chips = references || directive || !!edit;
    const activity = this.activity(session);
    const registeredSpace = (session ? 1 : scopeRows) + Number(!!activity) + 1 + Number(chips) + Number(goalVisible) + Number(showQueue) + questionRows;
    if (!session && area.width > 82) area = { ...area, x: area.x + Math.floor((area.width - 82) / 2), width: 82 };
    const lines = this.composerEditor().rows(Math.max(1, area.width - 5)).length;
    const preferred = expanded ? Math.floor(area.height * .68) : Math.max(4, Math.min(area.height >= 15 ? 8 : 4, lines + 2));
    const editorHeight = Math.max(1, Math.min(area.height - registeredSpace, preferred));
    const free = Math.max(0, area.height - editorHeight - registeredSpace);
    const bottom = area.y + area.height - 1 - (session || expanded ? 0 : Math.floor(free / 2));
    const editorY = bottom - editorHeight;
    const bodyY = area.y;
    const bodyHeight = editorY - bodyY - Number(chips) - Number(goalVisible) - Number(showQueue) - questionRows;
    if (session && bodyHeight > 0) {
      const height = bodyHeight - Number(!!activity);
      if (height > 0) this.timeline(view, { ...area, y: bodyY, height }, session);
      if (activity) view.text(area.x, bodyY + height, view.fit(activity, area.width), area.width, 'muted');
    } else if (!session && editorY > area.y) {
      const work = this.data.workspaces.find(item => item.id === this.home().workspace);
      const prompt = this.systemPrompt();
      const promptLabel = !prompt.available ? this.tr('tuiPromptUnavailable') : prompt.isDefault
        ? this.tr('defaultSystemPrompt') : this.tr('systemPrompt') + ' · ' + prompt.name;
      const choices: Choice[] = [
        { id: 'workspace', label: (work?.name ?? this.tr('chooseWorkspace')) + ' ▾',
          use: () => this.workspacePicker(), disabled: Boolean(this.draft().submission) },
        { id: 'system-prompt', label: promptLabel + ' ▾', use: () => this.chooseSystemPrompt(), disabled: this.pending === 'sending' },
      ];
      const scope = this.rowCount(view, area.width, choices) > 1 ? [{ id: 'home-scope', label: this.tr('tuiHomeOptions') + ' ▾',
        use: () => this.menu(this.tr('tuiHomeOptions'), choices, undefined, 'home-scope') }] : choices;
      const y = editorY - Number(chips) - 1;
      if (y > area.y) {
        const title = this.language().toLowerCase().startsWith('zh') ? '墨伴  Mokrew' : 'Mokrew';
        const x = area.x + Math.max(0, Math.floor((area.width - this.surface.textWidth(title)) / 2));
        view.text(x, y - 1, title, area.width - (x - area.x), 'accent');
      }
      view.buttons({ ...area, y: Math.max(area.y, y) }, scope);
    }
    if (showQueue) {
      const counts = [...new Set(items.map(item => item.kind))].map(kind =>
        this.tr(kind === 'queued' ? 'queued' : pendingLabels[kind]) + ' ' + items.filter(item => item.kind === kind).length);
      if (session?.queuePaused) counts.unshift(this.tr('queuePaused'));
      const label = 'F9 ' + counts.join(' · ') + ' ▾';
      const first = queued[0]?.input;
      const preview = first ? '  1. ' + clean(first.text.trim().replace(/\s+/gu, ' ') || first.references.map(referenceLabel).join(', ')) : '';
      view.control(area.x, bodyY + bodyHeight, area.width, { id: 'queue-preview', label, tone: 'accent',
        use: () => this.queueMenu() }, view.fit(label + preview, area.width));
    }
    if (questions?.current) {
      const label = 'F7 ' + this.tr('askUser') + ' (' + questions.items.length + ')  ▸  ' + clean(questions.current.current.question);
      view.control(area.x, bodyY + bodyHeight + Number(showQueue), area.width,
        { id: 'questions', label, tone: 'info', use: () => this.openQuestions() });
    }
    if (toolInput) {
      const label = this.tr('tuiToolInput') + ' · ' + toolInput.server;
      view.control(area.x, bodyY + bodyHeight + Number(showQueue) + Number(Boolean(questions)), area.width,
        { id: 'tool-input', label, tone: 'accent', use: () => showToolInput(this, toolInput) }, label + ' ▸ ' + clean(toolInput.message));
    }
    if (goalVisible && session && goal) {
      const state = goalStateLabel(session);
      const label = this.tr(state) + ' · ' + goal.objective.replace(/\s+/gu, ' ');
      view.control(area.x, editorY - Number(chips) - 1, area.width, {
        id: 'goal-controls', label, use: () => this.goalMenu(session), marker: { text: '◎', tone: goalTone(state) },
      }, view.fit(label, area.width - 4) + ' ▾');
    }
    const stale = staleQueueEdit(session, draft);
    const directiveLabel = stale ? this.tr('queueStale') + ' · F10' : edit ? this.tr('queueEdit', { id: edit.target.id }) : '^goal · ' + this.tr('goal');
    const directiveWidth = directive || edit ? Math.min(area.width, this.surface.textWidth(directiveLabel) + 4) : 0;
    if (directiveWidth) view.control(area.x, editorY - 1, directiveWidth, {
      id: edit ? 'queue-edit' : 'goal-marker', label: directiveLabel, tone: stale ? 'danger' : 'accent',
      use: () => edit ? this.restoreEditor(edit.previous) : this.removeDirective(),
    }, directiveLabel + ' ×');
    if (references && area.width - directiveWidth > 1) {
      let used = directiveWidth;
      for (const [i, ref] of draft.references.entries()) {
        const remaining = draft.references.length - i;
        const room = area.width - used;
        const width = Math.min(30, room - (remaining > 1 ? String(remaining).length + 3 : 0));
        const invalid = this.invalidTags.has(referenceKey(ref));
        const label = (invalid ? '! ' : '') + tagName(ref);
        const more = width < 6 || i > 0 && this.surface.textWidth(label) + 2 > width;
        const text = more ? '+' + remaining : view.fit(label, width - 2) + ' ×';
        const size = Math.min(room, this.surface.textWidth(text) + 1);
        view.control(area.x + used, editorY - 1, size, {
          id: i ? 'reference:' + i : 'reference-summary',
          label: more ? this.tr('moreReferences', { count: draft.references.length }) : tagName(ref, true),
          tone: invalid ? 'danger' : ref.kind === 'skill' ? 'accent' : 'info',
          use: () => this.removeReferences(i),
        }, text);
        if (more) break;
        used += size;
      }
    }
    if (this.openingField === 'composer' && !this.editing && !waiting) this.startEditing();
    view.field({ ...area, y: editorY, height: editorHeight }, {
      id: 'composer', label: this.tr('messageInput'), use: () => this.startEditing(), disabled: waiting,
    }, this.composerEditor(), this.pageState('input:' + this.draftKey()), {
      editing: Boolean(this.editing?.composer), placeholder: this.tr(canSteer(session, draft) ? 'queuePrompt' : 'messagePlaceholder'),
    });
    this.composerBar(view, { ...area, y: bottom, height: 1 }, session, references && area.width - directiveWidth > 1, directive, goalVisible);
  }

  private composerBar(view: View, area: TuiRect, session: Session | undefined, referencesVisible: boolean, directiveVisible: boolean, goalVisible: boolean): void {
    const buttons = this.composerChoices(session);
    const primary = buttons.find(choice => choice.id === 'primary');
    if (!primary) return;
    const rightWidth = Math.min(Math.max(4, area.width - 4), this.surface.textWidth(primary.label) + 2);
    const leftWidth = area.width - rightWidth - 1;
    const other = buttons.filter(choice => choice !== primary);
    if (!referencesVisible && this.draft().references.length) other.push({
      id: 'reference-summary', label: this.tr('tuiRemoveReferences'), use: () => this.removeReferences(),
    });
    if (!directiveVisible && this.draft().directive) other.push({ id: 'goal-marker', label: '^goal', use: () => this.removeDirective() });
    if (!goalVisible && session?.goal) other.push({ id: 'goal-controls', label: this.tr(goalStateLabel(session)), use: () => this.goalMenu(session) });
    const visible: Choice[] = [];
    const more: Choice = { id: 'composer-more', label: leftWidth >= 8 ? this.tr('more') + ' ▾' : '⋯',
      use: () => this.menu(this.tr('more'), other.filter(choice => !visible.includes(choice)), undefined, 'composer-more') };
    if (leftWidth > 0) {
      if (this.rowCount(view, leftWidth, other) === 1) visible.push(...other);
      else {
        // A failed turn must still offer recovery when provider controls crowd the bar.
        for (const id of ['resume', 'model', 'permission', 'provider']) {
          const choice = other.find(item => item.id === id);
          if (choice && this.rowCount(view, leftWidth, [...visible, choice, more]) === 1) visible.push(choice);
        }
        visible.sort((a, b) => other.indexOf(a) - other.indexOf(b));
        visible.push(more);
      }
      view.buttons({ ...area, width: leftWidth }, visible);
    }
    const label = this.surface.textWidth(primary.label) <= rightWidth - 2 ? primary.label
      : primary.label.endsWith(' ▾') ? '↑▾' : primary.label === this.tr('stop') ? '■' : '↑';
    view.control(area.x + area.width - rightWidth, area.y, rightWidth, { ...primary, tone: 'accent' }, ' ' + label + ' ', 'right');
  }

  private timeline(view: View, area: TuiRect, session: Session): void {
    const viewport = this.body.viewport(this.data, session, area.width, this.language(), this.tr);
    const positions = this.preference.positions ??= {};
    const pages = positions[session.id] ??= { v: 0, h: 0, follow: true };
    const anchor = !pages.follow && pages.anchor ? viewport.offset(pages.anchor.id, pages.anchor.inset) : undefined;
    // Shift page boundaries together when the visible width changes. Moving either way must
    // still show every line, even when the first or last page needs extra context.
    if (pages.follow || viewport.length <= area.height) delete pages.leading;
    else if (anchor !== undefined && pages.anchor?.row !== undefined) {
      const start = Math.max(0, anchor - Math.min(pages.anchor.row, area.height - 1));
      pages.leading = (area.height - start % area.height) % area.height;
    }
    const leading = (pages.leading ?? 0) % area.height;
    if (anchor !== undefined) pages.v = Math.floor((anchor + leading) / area.height);
    const regionId = 'timeline:' + session.id;
    const horizontal = this.surface.page(viewport.columns, viewport.textWidth, pages.h);
    const range = view.page(regionId, area, viewport.length + leading, horizontal, pages, '', region => this.horizontal(region), 0);
    range.start = Math.max(0, Math.min(range.start - leading, viewport.length - area.height));
    range.end = Math.min(viewport.length, range.start + area.height);
    if (!pages.follow && !pages.anchor) setOptionalField(pages, 'anchor', viewport.locate(range.start));
    let titleWidth = range.headerWidth;
    if (!pages.follow && range.end < viewport.length && titleWidth > 0) {
      const label = this.tr('jumpLatest');
      const text = this.surface.textWidth(label) + 3 <= titleWidth ? label : '↧';
      const width = this.surface.textWidth(text);
      view.control(area.x + titleWidth - width, 0, width, { id: regionId + ':latest', label, tone: 'accent', use: () => {
        pages.follow = true;
        delete pages.anchor;
        this.remember();
      } }, text);
      titleWidth -= width + 1;
    }
    view.text(area.x, 0, session.name, titleWidth, 'accent');
    view.focusablePager(regionId, (region, step) => this.turnPage(region, step));
    const visible = viewport.slice(range.start, range.end);
    for (const [i, row] of visible.entries()) {
      const y = area.y + i;
      const { replyWidth, tone } = row;
      const x = area.x + (replyWidth === undefined ? 0 : 2);
      const width = replyWidth === undefined ? area.width : viewport.textWidth;
      if (replyWidth !== undefined) view.text(area.x, y, ' '.repeat(replyWidth + 4), replyWidth + 4, 'assistant');
      if (row.rightWidth !== undefined) {
        const text = tone === 'user' ? ' ' + row.text + ' '.repeat(row.rightWidth - this.surface.textWidth(row.text) - 1) : row.text;
        view.text(area.x + area.width - row.rightWidth, y, text, row.rightWidth, tone);
      } else if (row.markdown) view.markdown({ x, y, width, height: 1 }, row.markdown, row.wide ? range.left : 0, tone);
      else view.text(x, y, row.wide ? this.surface.columns(row.text, range.left, width) : row.text, width, tone);
    }
  }

  private settingsView(view: View, area: TuiRect): void {
    const sections = this.settings.sections();
    const selected = sections.find(choice => choice.id === 'settings:' + this.settings.section);
    if (!selected) return;
    const choices = this.rowCount(view, area.width, sections) > 1 ? [{ id: 'settings:sections', label: selected.label + ' ▾',
      use: () => this.menu(this.tr('settings'), sections, selected.id, 'settings:sections') }]
      : sections.map(choice => ({ ...choice, tone: choice === selected ? 'accent' as const : 'normal' as const }));
    const y = view.buttons(area, choices) + Number(area.height > 2);
    const scope = 'settings:' + this.settings.section + ':' + (this.settings.providerId ?? '');
    view.list(scope, { ...area, y, height: Math.max(1, area.y + area.height - y) }, this.settings.rows(), this.pageState(scope),
      '', region => this.horizontal(region));
  }

  private paint(frame: TuiFrame): void {
    const { columns, rows } = frame;
    const preference = this.appearance().theme;
    const mode = preference === 'system' ? this.preference.theme ?? defaultAppearance.theme : preference;
    const theme = palettes[mode];
    const styles: ViewStyles = {
      normal: { fg: theme.text, bg: theme.background }, muted: { fg: theme.muted, bg: theme.background },
      accent: { fg: theme.accent, bg: theme.background }, danger: { fg: theme.danger, bg: theme.background },
      focus: { fg: theme.background, bg: theme.accent },
      input: { fg: theme.text, bg: theme.subtle },
      user: { fg: '#ffffff', bg: '#000000' },
      assistant: { fg: theme.text, bg: mode === 'dark' ? '#414141' : '#f6f8fa' },
      secondary: { fg: mode === 'dark' ? '#b4b7bb' : '#50555d', bg: theme.background },
      detail: { fg: theme.text, bg: mode === 'dark' ? theme.subtle : theme.surface },
      success: { fg: theme.success, bg: theme.background }, warning: { fg: theme.warning, bg: theme.background },
      info: { fg: theme.info, bg: theme.background },
    };
    frame.fill(styles.normal);
    if (columns < 12 || rows < 5) {
      frame.put(0, 0, this.status || this.tr('connected'), columns, styles.muted);
      return;
    }
    const current = this.currentSession();
    const approval = this.pendingReview(current);
    const panel = this.activeLayer()?.questions;
    if (panel && (approval || this.questions(current) !== panel.forms)) this.closeLayer();
    const openedApproval = this.layers.findIndex(layer => layer.approval);
    if (openedApproval >= 0 && this.layers[openedApproval]?.approval?.review.id !== approval?.id) {
      while (this.layers.length > openedApproval) this.closeLayer();
    }
    if (this.preference.page === 'conversation') {
      const menuTurnId = this.activeLayer()?.turnId;
      if (menuTurnId && (approval || menuTurnId !== this.composerState(current).turnId)) this.closeLayer();
      const top = this.activeLayer();
      if (approval && !top?.approval && top?.anchor !== 'page-menu') this.approval();
      if (!approval && !top && this.resumeEditing) {
        if (current?.id === this.resumeEditing) this.openingField = 'composer';
        this.resumeEditing = undefined;
      }
    }

    const [mcpInput] = sessionInputs(this.data, current);
    if (this.preference.page === 'conversation' && mcpInput && this.mcpInputShown !== mcpInput.id && !this.activeLayer()) {
      this.mcpInputShown = mcpInput.id;
      showToolInput(this, mcpInput);
    }

    const limit = Math.min(columns, 108);
    const margin = limit >= 30 ? 2 : 1;
    const session = this.preference.page === 'conversation' ? current : undefined;
    const headerHeight = rows >= (session ? 6 : 8) ? 2 : 1;
    const content = { x: Math.floor((columns - limit) / 2) + margin, y: headerHeight, width: limit - margin * 2,
      height: rows - headerHeight - 1 };
    if (this.preference.page === 'conversation' && !current && this.preference.session) delete this.preference.session;
    const page = this.preference.page;
    const label = pageLabels.find(([id]) => id === page);
    if (!label) return;
    const title = page === 'conversation' ? this.tr('sessionHome') : this.tr(label[1]);
    const view = new View(frame, this.surface, this.nav(this.preference.page), styles);
    if (!session) view.text(content.x, 0, title, content.width, 'accent');
    if (headerHeight === 2) view.text(content.x, 1, '─'.repeat(content.width), content.width, 'muted');
    if (page === 'tree') this.treeView(view, content);
    else if (page === 'archive') this.renderTree(view, content, 'archive');
    else if (page === 'settings') this.settingsView(view, content);
    else this.conversation(view, content);
    const pageLabel = 'F2 ' + this.tr('pageMenu');
    const pageWidth = Math.min(content.width, this.surface.textWidth(pageLabel));
    view.control(content.x, rows - 1, pageWidth, {
      id: 'page-menu', label: pageLabel, use: () => this.pageMenu(), tone: 'muted',
    });
    const diagnostic = this.diagnostics.recent(session?.id, this.data);
    const notice = this.remoteOffline ? this.tr('reconnecting') : this.status || diagnostic?.message || '';
    const tone = this.remoteOffline ? 'warning' : this.status ? this.statusTone
      : diagnostic?.level === 'error' ? 'danger' : diagnostic?.level === 'warning' ? 'warning' : 'muted';
    let left = pageWidth + 2;
    if (notice) {
      const text = (tone === 'danger' ? '× ' : tone === 'warning' ? '! ' : '') + notice;
      view.text(content.x + left, rows - 1, text, content.width - left, tone);
      left += this.surface.textWidth(text) + 2;
    }
    const target = this.ssh?.state.target;
    const runtime = target ? this.tr(this.remoteOffline ? 'runtimeRemoteOffline' : 'runtimeRemote', { host: target.host })
      : this.ssh ? this.tr('runtimeLocal') : '';
    const account = target ? this.localAccount : this.data.account;
    const accountStatus = account ? (account.profile
      ? account.profile.name + (account.state === 'offline' ? ' · ' + this.tr('accountOffline') : '')
      : this.tr(account.state === 'authorizing' ? 'accountWaiting' : 'accountSignedOut')) : '';
    const turnAction = this.editing?.composer && canSteer(current, this.draft()) ? this.composerState(current).action : undefined;
    const navigation = this.activeLayer()?.approval ? this.tr('tuiApprovalKeys')
      : this.activeLayer()?.questions ? this.tr('tuiQuestionKeys')
      : this.editing?.composer && this.draft().queueEdit ? this.tr('editingQueued')
      : turnAction === 'stop' ? this.tr('editingEmptyTurn')
      : turnAction === 'queue' || turnAction === 'steer' ? this.tr('editingDuringTurn', { action: this.tr(composerActionLabels[turnAction]) })
      : this.editing?.composer ? this.tr('editingInput') + (content.width >= 90 && !current ? ' · ' + this.tr('tuiReferenceKeys') : '')
      : this.tr('navigationFocus');
    const space = content.width - left;
    const statusLine = [runtime, notice ? '' : navigation].filter(Boolean).join('  ·  ');
    let footer = statusLine;
    if (accountStatus) {
      for (const label of [this.tr('account') + ' ' + accountStatus, accountStatus]) {
        const line = [statusLine, label].filter(Boolean).join('  ·  ');
        if (this.surface.textWidth(line) <= space) { footer = line; break }
      }
    }
    view.text(content.x + left, rows - 1, view.fit(footer, space), space, 'muted');
    const layer = this.activeLayer();
    view.finish(layer ? undefined : this.openingField, !layer, layer ? undefined : this.pageFocus);
    this.openingField = undefined;
    this.referenceView = undefined;
    const overlayStyles: ViewStyles = {
      ...styles, secondary: { ...styles.secondary, bg: theme.subtle }, info: { ...styles.info, bg: theme.subtle },
      warning: { ...styles.warning, bg: theme.subtle },
      normal: { ...styles.normal, bg: theme.subtle }, muted: { ...styles.muted, bg: theme.subtle },
      accent: { ...styles.accent, bg: theme.subtle }, danger: { ...styles.danger, bg: theme.subtle },
      input: { fg: theme.text, bg: theme.surface },
    };
    if (!layer) {
      this.pageFocus = undefined;
      this.view = view;
      if (this.editing?.composer && this.completion.trigger) this.paintReferences(frame, overlayStyles, view);
      return;
    }

    let parent = view;
    for (const current of this.layers) parent = this.paintLayer(frame, overlayStyles, parent, view, current, current === layer);
    this.view = parent;
    this.pageFocus = undefined;
  }

  private paintLayer(frame: TuiFrame, styles: ViewStyles, parent: View, page: View,
    layer: Layer, active: boolean): View {
    const modal = new View(frame, this.surface, this.nav(layer.id), styles);
    if (layer.questions) {
      layer.questions.paint(modal, active);
      return modal;
    }
    if (layer.approval) {
      layer.approval.paint(modal, active);
      return modal;
    }
    const items = layer.rows();
    const editing = this.editing?.id.startsWith(layer.id + ':') ? this.editing : undefined;
    const anchor = layer.anchor ? parent.anchor(layer.anchor) ?? page.anchor(layer.anchor) ?? page.anchor('composer-more') ?? page.anchor('home-scope') : undefined;
    if (layer.command) { this.paintCommandPalette(modal, layer, items, active); return modal }
    if (layer.dropdown) { this.paintDropdown(modal, layer, items, anchor, active); return modal }
    const { columns, rows } = frame;
    const longest = items.reduce((width, item) => Math.max(width, this.surface.textWidth(item.label) + 6), 0);
    const width = Math.min(columns - 2, Math.min(78, Math.max(34, longest)));
    const status = layer.status;
    const chrome = status ? 4 : 3;
    const height = Math.min(rows >= 7 ? rows - 2 : rows, editing?.multiline ? 11 : Math.max(5, items.length + chrome));
    const area = this.centered(frame, width, height);
    modal.bounds = area;
    modal.clear(area);
    modal.box(area, layer.title, 'muted');
    if (editing) {
      const choice = items.find(item => item.id === editing.id);
      if (!choice) return modal;
      const editor = { x: area.x + 1, y: area.y + 1, width: area.width - 2, height: area.height - 3 };
      modal.field(editor, choice, editing.model, this.pageState(editing.id), { editing: true, ...optionalField('secret', editing.secret),
        label: choice.label, prefix: editing.multiline ? '' : '› ' });
      modal.text(editor.x + 1, area.y + area.height - 2, this.tr('tuiFieldKeys'), editor.width - 2, 'muted');
      modal.finish(editing.id, active);
      return modal;
    }
    const list = { x: area.x + 2, y: area.y + 2, width: area.width - 4, height: Math.max(1, area.height - chrome) };
    const pages = this.pageState(layer.id);
    const selected = items.findIndex(item => item.id === layer.preferred);
    if (selected >= 0) pages.v = Math.floor(selected / list.height);
    modal.list(layer.id, list, items, pages, '', region => this.horizontal(region));
    if (status) modal.text(list.x, area.y + area.height - 2, status, list.width, 'muted');
    modal.finish(layer.preferred, active, active ? this.pageFocus : undefined);
    delete layer.preferred;
    return modal;
  }

  private paintCommandPalette(view: View, layer: Layer, items: Choice[], active: boolean): void {
    const { columns, rows } = view.frame;
    const palette = layer.command;
    if (!palette) return;
    const width = Math.min(columns - 2, 84, Math.max(34, Math.floor(columns * .76)));
    const height = Math.min(rows >= 9 ? rows - 2 : rows, 12);
    const area = this.centered(view.frame, width, height);
    view.bounds = area;
    view.clear(area);
    const showHeading = height >= 7;
    const showFooter = height >= 6;
    const inset = width >= 34 ? 2 : 1;
    const left = area.x + inset;
    const inner = width - inset * 2;
    const itemY = area.y + (showHeading ? 3 : 2);
    const list = { x: left, y: itemY, width: inner, height: Math.min(6, Math.max(1,
      height - (itemY - area.y) - 1 - Number(showFooter))) };
    view.box(area, '', 'muted');
    const field = layer.id + ':input';
    view.field({ x: left, y: area.y + 1, width: inner, height: 1 }, { id: field, label: layer.title, use() {} },
      palette.editor, this.pageState(field), { editing: true, placeholder: this.tr('tuiCommandPlaceholder'), prefix: ':', bar: true });
    const hosts = /^\s*connect\s/iu.test(palette.editor.value);
    const label = hosts ? this.tr('tuiCommandHosts') : this.tr('tuiCommandCandidates');
    if (showHeading) view.text(left, area.y + 2, '─'.repeat(inner), inner, 'muted');
    view.panelRows(layer.id, list, items, palette.selection.index(items), {
      headerY: showHeading ? area.y + 2 : area.y, title: showHeading ? ' ' + label + ' ' : '', active,
    });
    if (!items.length) view.text(left + 1, itemY, palette.error && !showFooter ? palette.error
      : this.tr(hosts ? 'tuiCommandHostInput' : 'tuiCommandNoMatch'), inner - 1, palette.error && !showFooter ? 'danger' : 'muted');
    if (showFooter) {
      const footer = width >= 58 ? this.tr('tuiCommandKeys') : '↑↓  Tab  Enter  Esc';
      view.text(left, area.y + height - 2, palette.error ?? footer, inner, palette.error ? 'danger' : 'muted');
    } else if (palette.error && items.length) view.text(left, area.y + height - 1, palette.error, inner, 'danger');
    view.finish(field, active);
  }

  private paintDropdown(view: View, layer: Layer, choices: Choice[], anchor: TuiRect | undefined, active: boolean): void {
    const dropdown = layer.dropdown;
    if (!dropdown) return;
    const { columns, rows } = view.frame;
    const contentWidth = view.panelWidth(dropdown.choices, dropdown.current);
    const width = Math.min(columns - 2, 72, Math.max(18, anchor?.width ?? 0, contentWidth + 2));
    const filter = dropdown.filter?.mode === 'field' ? dropdown.filter.editor : undefined;
    const chrome = filter ? 3 : 2;
    const desired = Math.max(1, Math.min(8, dropdown.choices.length)) + chrome;
    const height = Math.min(desired, rows >= 7 ? rows - 2 : rows);
    const area = anchor ? this.anchored(view.frame, anchor, width, height, chrome + 1) : this.centered(view.frame, width, height);
    view.bounds = area;
    view.clear(area);
    const list = { x: area.x + 1, y: area.y + chrome - 1, width: area.width - 2, height: Math.max(1, area.height - chrome) };
    view.box(area, layer.title, 'muted', choices.length > list.height ? 10 : 0);
    view.panelRows(layer.id, list, choices, dropdown.selection.index(choices), { ...optionalField('current', dropdown.current), headerY: area.y, active });
    let focus = dropdown.selection.selected(choices)?.id;
    if (filter) {
      focus = layer.id + ':filter';
      view.field({ x: list.x, y: area.y + 1, width: list.width, height: 1 }, { id: focus, label: this.tr('search'), use() {} },
        filter, this.pageState(focus), { editing: true, placeholder: this.tr('search'), prefix: '⌕ ', bar: true });
    }
    const query = dropdown.filter?.mode === 'typing' ? dropdown.filter.editor.value.trim() : '';
    if (query) view.text(list.x + 1, area.y + area.height - 1, ' ' + query + ' ', list.width - 2, 'muted');
    if (!choices.length) view.text(list.x + 1, list.y, this.tr('noMatch'), list.width - 1, 'muted');
    view.finish(focus, active);
  }

  private paintReferences(frame: TuiFrame, styles: ViewStyles, page: View): void {
    const trigger = this.completion.trigger;
    if (!trigger) return;
    const anchor = page.fieldAt('composer')?.caret;
    if (!anchor) return;
    const { columns } = frame;
    const status = this.completion.pending ? this.tr('referenceSearching') : this.completion.error ? this.tr('referenceSearchFailed')
      : this.completion.limited ? this.tr('referenceLimited') : !this.completion.items.length ? this.tr('noMatch') : '';
    const scope = trigger.kind === 'skill' || trigger.kind === 'directive' ? '' : this.tr(this.completion.shownScope === 'global' ? 'referenceGlobalScope' : 'referenceWorkspaceScope')
      + (this.completion.canSwitchScope && columns >= 38 ? ' ⇄ Ctrl+G' : '');
    const title = this.tr(trigger.kind === 'directive' ? 'directive'
      : trigger.kind === 'skill' ? 'chooseSkillReference' : trigger.kind === 'file' ? 'referenceFiles' : 'referenceDirectory');
    const chrome = scope && status ? 5 : 4;
    const area = this.anchored(frame, anchor, Math.min(columns - 2, 66), Math.min(12, Math.max(5, this.completion.items.length + chrome)));
    const view = new View(frame, this.surface, this.nav('reference-menu'), styles);
    view.bounds = area;
    view.clear(area);
    view.box(area, title);
    const inner = { x: area.x + 2, y: area.y + 2, width: area.width - 4, height: Math.max(1, area.height - chrome) };
    const choices = this.completion.items.map((item, index): Choice => ({ id: 'candidate:' + index,
      label: item.name, ...optionalField('detail', item.detail === item.name ? undefined : item.detail),
      use: () => this.chooseReference(item),
    }));
    view.panelRows('reference-menu', inner, choices, this.completion.selection, { showKeys: false });
    if (scope) {
      const width = Math.min(inner.width, this.surface.textWidth(scope));
      view.control(inner.x, area.y + area.height - 2, width, {
        id: 'reference-scope', label: scope, disabled: !this.completion.canSwitchScope, use: () => this.completion.toggleScope(),
      });
    }
    if (status) view.text(inner.x, area.y + area.height - (scope ? 3 : 2), status, inner.width, 'muted');
    view.finish('candidate:' + this.completion.selection);
    if (view.contains(anchor.x, anchor.y)) frame.hideCursor?.();
    this.referenceView = view;
  }

  private centered(frame: TuiFrame, width: number, height: number): TuiRect {
    return { x: Math.floor((frame.columns - width) / 2), y: Math.floor((frame.rows - height) / 2), width, height };
  }

  private anchored(frame: TuiFrame, anchor: TuiRect, width: number, height: number, minimum = 5): TuiRect {
    const top = frame.rows >= 7 ? 1 : 0;
    const viewport = { x: 1, y: top, width: frame.columns - 2, height: frame.rows - top * 2 };
    const area = this.surface.overlay(viewport, anchor, width, height, Math.min(minimum, height));
    return area.y >= anchor.y + anchor.height || area.y + area.height <= anchor.y ? area : viewport;
  }

  private refresh(): Promise<void> {
    if (this.snapshotRequest) return this.snapshotRequest;
    const revision = this.data.revision;
    const signal = AbortSignal.any([this.lifetime.signal, AbortSignal.timeout(sendConfirmationMs)]);
    const request = this.call('runtime.snapshot', {
      sessionRevision: this.data.revision, sessionBoot: this.data.cursor.boot,
    }, signal).then(readPartialSnapshot).then(async next => {
      const previous = this.data.cursor;
      if (next.cursor.boot === previous.boot && next.cursor.sequence < previous.sequence) return;
      if (next.tree !== this.data.tree) throw new Error(this.tr('eventConnectionFailed'));
      if (next.revision !== revision || next.cursor.boot !== previous.boot || this.remoteOffline) {
        this.acceptDrafts(await this.call('workbench.list', {}, signal).then(readWorkbenchRecords));
      }
      this.data = { ...next, sessions: next.sessions ?? this.data.sessions };
    }).finally(() => { this.snapshotRequest = undefined });
    this.snapshotRequest = request;
    return request;
  }

  private async followLocalAccount(signal: AbortSignal): Promise<void> {
    if (!this.ssh?.state.target) return;
    const local = this.ssh.client;
    // The routed event stream already represents this TUI for runtime ownership.
    while (!signal.aborted) {
      try {
        const next = await local.call('account.status', {}, AbortSignal.any([signal, AbortSignal.timeout(5000)])).then(readAccountStatus);
        const dirty = JSON.stringify(next) !== JSON.stringify(this.localAccount);
        this.localAccount = next;
        if (dirty && !signal.aborted) this.surface.repaint();
      } catch { /* The local connection can recover independently of the SSH target. */ }
      if (!signal.aborted) await delay(500, undefined, { ref: false, signal }).catch(() => {});
    }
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
    let initial = true;
    const following = followEvents({
      signal: events.signal,
      current: () => this.data.cursor,
      refresh: async () => {
        await this.refresh();
        if (this.status === this.tr('disconnected')) this.notify('');
        if (initial || this.remoteOffline) this.syncDrafts();
        initial = false;
        this.remoteOffline = false;
        this.surface.repaint();
      },
      subscribe: (changed, signal) => this.client.subscribe(changed, signal),
      disconnected: () => { this.remoteOffline = true; this.surface.repaint() },
    });
    const input = (event: TuiInput) => {
      if (event.kind === 'key' && event.ctrl && event.name === 'c') {
        this.exit?.();
        return;
      }
      this.serial = this.serial.then(async () => {
        if (this.stopped) return;
        try { this.notify(''); await this.input(event) }
        catch (error) {
          if (connectionInterrupted(error)) this.notify(this.tr(this.draft().submission ? 'sendFailed' : 'disconnected'), 'danger');
          else this.notify(errorText(error), 'danger');
        }
        this.surface.repaint('input');
      });
    };
    const localAccount = this.followLocalAccount(events.signal);
    try { await this.surface.run({ render: frame => this.paint(frame), input }, screen.signal) }
    finally {
      this.stopped = true;
      clearTimeout(this.activityTimer);
      this.completion.close();
      events.abort();
      if (this.preferenceTimer) this.save();
      const timeout = AbortSignal.timeout(1000);
      // Also cover saves already in flight if the connection stalls past the exit deadline.
      for (const write of this.dirtyDrafts.values()) this.retainDraft(write);
      for (const { timer, write } of this.pendingDrafts.values()) {
        clearTimeout(timer);
        void this.writeDraft(write, timeout);
      }
      this.pendingDrafts.clear();
      const settled = Promise.allSettled(this.draftWrites.values());
      await Promise.race([settled, delay(1000, undefined, { ref: false, signal: timeout }).catch(() => undefined)]);
      this.lifetime.abort();
      await Promise.all([following, localAccount]);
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
    let state = runtime.local ? await control.call('runtime.ssh.status').then(readRuntimeConnection).catch(() => undefined) : undefined;
    await withTuiFramework(async framework => {
      let notice = '';
      for (;;) {
        const client = state?.target ? await connectLocal(dataDirectory(), 'tui', { scope, route: state.target.route }) : control;
        if (!client) throw new Error('本机运行端未启动');
        const snap = await client.call('runtime.snapshot', {}, AbortSignal.timeout(sendConfirmationMs)).then(readSnapshot);
        const file = join(root, encodeURIComponent(snap.tree) + '.json');
        const drafts = await client.call('workbench.list', {}, AbortSignal.timeout(sendConfirmationMs)).then(readWorkbenchRecords);
        const tui = new Tui(client, snap, file, drafts, framework.createSurface(), runtime.exitAffectsOthers,
          state && { client: control, state }, runtime.local ? control : undefined);
        if (notice) { tui.notify(notice, 'danger'); notice = '' }
        const next = await tui.run();
        if (!next) break;
        try { state = await control.call('runtime.ssh.' + next.action, next.action === 'use' ? { id: next.id } : {}).then(readRuntimeConnection) }
        catch (error) {
          notice = errorText(error);
          if (next.action === 'use') await control.call('runtime.ssh.cancel', { id: next.id }, AbortSignal.timeout(1000)).catch(() => {});
        }
      }
    });
  } finally { await runtime.close() }
}
