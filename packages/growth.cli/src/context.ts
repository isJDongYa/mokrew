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
import { optionalField } from '@mokrew/contracts/field-values';
import { readSnapshot } from '@mokrew/workbench/action-results';
import { readDraft, readMessageReceipt } from '@mokrew/contracts/action-results';
import type { Draft, Session, Workspace } from '@mokrew/contracts/schema';
import { providerModels, withDefaultThinking } from '@mokrew/contracts/schema';
import { receiptLookupMs, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import type { Client } from '@mokrew/tree/transport';
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import { pageKey, Profile, selectNumber } from './profile.js';

export class Context {
  readonly state;
  readonly workspace;
  readonly session;
  readonly page;

  private constructor(readonly client: Client, readonly snapshot: Snapshot, readonly profile: Profile, readonly signal: AbortSignal,
    readonly remote: boolean) {
    this.state = profile.read(snapshot.tree);
    this.workspace = snapshot.workspaces.find(item => item.id === this.state.focus?.workspace.id)
      ?? snapshot.workspaces.find(item => item.id === snapshot.defaultWorkspaceId);
    this.session = snapshot.sessions.find(item => !item.archive && item.workspaceId === this.workspace?.id
      && item.id === this.state.focus?.session?.id);
    this.page = this.workspace && pageKey(this.workspace.id, this.session?.id);
  }

  static async open(client: Client, profile: Profile, signal: AbortSignal, remote = false): Promise<Context> {
    const load = async () => new Context(client,
      await client.call('runtime.snapshot', {}, AbortSignal.any([signal, AbortSignal.timeout(sendConfirmationMs)])).then(readSnapshot), profile, signal, remote);
    const context = await load();
    if (!context.page || !context.workspace) return context;
    const pending = context.state.submissions[context.page];
    if (!pending) return context;
    const lookup = AbortSignal.any([signal, AbortSignal.timeout(receiptLookupMs)]);
    const previous = await client.call('message.receipt', { requestId: pending.requestId, optional: true }, lookup).then(readMessageReceipt)
      .catch(() => { signal.throwIfAborted(); return null });
    if (!previous) return context;
    const session = context.snapshot.sessions.find(item => item.id === previous.receipt.sessionId);
    const draft = await context.draft();
    if (draft.pendingRequestId === pending.requestId && previous.receipt.submissionId !== String(draft.version)) return context;
    profile.accept(context.snapshot.tree, context.workspace, context.page, previous.receipt, !context.session, session?.name);
    return load();
  }

  call(action: string, args: Record<string, unknown> = {}) {
    return this.client.call(action, args, this.signal);
  }

  needWorkspace(): Workspace {
    if (!this.workspace) throw new Error('请先用 mk ws ls 查看工作区，再用 mk ws use <序号> 选择。');
    return this.workspace;
  }

  needSession(): Session {
    if (!this.session) throw new Error('当前位于会话首页。请先发送草稿，或用 mk ss ls 查看已有会话，再用 mk ss use <序号> 选择。');
    return this.session;
  }

  focus(workspace: Workspace, session?: Session) {
    this.profile.focus(this.snapshot.tree, this.state.focus, workspace, session);
  }

  draftTarget(allocateSlot = true) {
    if (this.session) return { kind: 'message', session: this.session.id };
    if (!this.snapshot.available.homeDraftSlots) throw new Error('请更新运行端以使用终端独立的首页草稿');
    const workspace = this.needWorkspace();
    const slot = this.state.homeSlot ?? (allocateSlot ? this.profile.allocateHomeSlot(this.snapshot.tree) : undefined);
    return { kind: 'message', workspace: workspace.id, slot };
  }

  async draft(): Promise<Draft> {
    const target = this.draftTarget(false);
    if (target.session || target.slot) return this.call('draft.show', target).then(readDraft);
    return { kind: 'message', target: 'workspace:' + target.workspace, body: '', version: 0, references: [] };
  }

  numbered<T extends { id: string }>(key: string, entries: readonly T[]) {
    this.profile.update(this.snapshot.tree, next => { next.numbers[key] = entries.map(entry => entry.id) });
    return entries.map((entry, index) => ({ ...entry, number: index + 1 }));
  }

  selector(key: string, input: string, listCommand: string) {
    return { id: selectNumber(input, this.state.numbers[key], listCommand), exact: input.startsWith('id:') || /^\d+$/u.test(input) };
  }

  modelContext() {
    const choice = this.page ? this.state.choices[this.page] : undefined;
    const { providers, defaultModel, activeProviderId } = this.snapshot;
    const providerId = choice?.providerId ?? this.session?.model?.providerId ?? activeProviderId
      ?? defaultModel?.providerId ?? (providers.length === 1 ? providers[0]?.id : undefined);
    const provider = providers.find(item => item.id === providerId);
    const models = provider ? providerModels(provider) : [];
    const saved = this.session?.model?.providerId === providerId ? this.session?.model : undefined;
    const preferred = defaultModel?.providerId === providerId ? defaultModel : undefined;
    const candidates = [choice?.modelId, saved?.modelId, preferred?.modelId];
    const model = candidates.map(id => models.find(item => item.id === id)).find(Boolean) ?? models[0];
    if (!provider || !model) return { provider, providerId, models, model, selection: undefined };
    const explicitThinking = choice?.modelId === model.id && choice.thinking !== undefined;
    const prior = [saved, preferred].find(item => item?.modelId === model.id);
    const thinking = explicitThinking ? choice?.thinking ?? undefined : prior?.thinking;
    const capability = model.thinking;
    const compatible = capability.adjustable !== false && capability.reasoning !== false
      && (!thinking?.level || capability.levels?.includes(thinking.level) !== false)
      && (!thinking?.mode || capability.modes?.includes(thinking.mode) !== false)
      && (thinking?.budget === undefined
        || (thinking.budget >= (capability.budget?.min ?? 0) && thinking.budget <= (capability.budget?.max ?? Infinity)));
    const selection = withDefaultThinking({ providerId: provider.id, modelId: model.id,
      ...optionalField('thinking', compatible ? thinking : undefined) }, model);
    return { provider, providerId, models, model, selection };
  }

  permission() {
    return this.session?.permissionMode ?? (this.page ? this.state.permissions[this.page] : undefined) ?? 'read-only';
  }
}
