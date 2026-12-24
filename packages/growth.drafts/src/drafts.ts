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
import { setOptionalField, itemAt } from '@mokrew/contracts/field-values';
import { decodeJson } from '@mokrew/contracts/json-values';
import { randomUUID } from 'node:crypto';
import type { Draft, WorkbenchRecord } from '@mokrew/contracts/schema';
import { defaultPromptId, optionalString, record, string, strings } from '@mokrew/contracts/schema';
import { mergeReferences, parseReferences, referenceKey } from '@mokrew/contracts/references';
import type { Templates, Workspaces } from '@mokrew/contracts/catalog';
import type { CredentialEnvironment } from '@mokrew/contracts/environment';
import type { Models } from '@mokrew/growth.models/models';
import type { Operations } from '@mokrew/contracts/operations';
import type { Settings } from '@mokrew/growth.settings/settings';
import type { Sessions } from '@mokrew/growth.sessions/sessions';
import type { Store } from '@mokrew/storage';

type DraftTarget = Pick<Draft, 'kind' | 'target' | 'slot'>;
const sameTarget = (draft: Draft, target: DraftTarget) =>
  draft.kind === target.kind && draft.target === target.target && draft.slot === target.slot;
const emptyDraft = (target: DraftTarget): Draft =>
  ({ ...target, body: target.kind === 'message' ? '' : '{}', version: 0, references: [] });
export class Drafts {
  constructor(readonly store: Store, readonly workspaces: Pick<Workspaces, 'workspace'>,
    readonly sessions: Pick<Sessions, 'get' | 'submit'>, readonly models: Pick<Models, 'setProvider' | 'validateSelection'>,
    readonly settings: Pick<Settings, 'apply' | 'protect'>, private readonly credentials: CredentialEnvironment,
    private readonly validator: Pick<Sessions, 'validateReferences'>, private readonly prompts: Pick<Templates, 'template'>) {}

  private identify(args: Record<string, unknown>): DraftTarget {
    const kind = string(args.kind, '草稿类型');
    if (kind !== 'message' && kind !== 'provider' && kind !== 'settings') throw new Error('草稿类型无效');
    const slot = optionalString(args.slot, '首页草稿位置');
    if (slot && (kind !== 'message' || args.session !== undefined || args.workspace === undefined || !/^[\w-]{1,128}$/u.test(slot))) {
      throw new Error('首页草稿位置无效');
    }
    if (kind === 'provider') return { kind, target: string(args.id, 'Provider ID') };
    if (kind === 'settings') return { kind, target: optionalString(args.scope, '设置范围') ?? 'runtime' };
    if (args.session !== undefined) return { kind, target: this.sessions.get(string(args.session, '会话')).id };
    if (args.workspace !== undefined) {
      return { kind, target: 'workspace:' + this.workspaces.workspace(string(args.workspace, '工作区')).id, ...(slot !== undefined && { slot }) };
    }
    return { kind, target: 'new' };
  }
  private expose(draft: Draft): Omit<Draft, 'secret'> & { hasKey: boolean } {
    const { secret, ...display } = draft;
    return { ...display, hasKey: Boolean(secret) };
  }
  workbench(): WorkbenchRecord[] {
    return this.store.read().workbench ?? [];
  }
  saveWorkbench(args: unknown): WorkbenchRecord | null {
    const data = record(args);
    const kind = data.kind;
    if (kind !== 'composer' && kind !== 'editor' && kind !== 'editors' && kind !== 'tools') throw new Error('工作台记录类型无效');
    const slot = string(data.slot, '工作台记录 ID');
    const reference = optionalString(data.session, '会话');
    const session = reference ? this.sessions.get(reference) : undefined;
    const localFile = kind === 'editor' && data.file === true;
    const workspaceId = localFile ? undefined : session ? session.workspaceId : this.workspaces.workspace(string(data.workspace, '工作区')).id;
    if (!localFile && !workspaceId) throw new Error('会话缺少工作区');
    const sessionId = localFile ? undefined : session?.id;
    if (kind === 'composer' && slot !== (sessionId ?? 'new:workspace:' + workspaceId)) throw new Error('草稿位置与会话或工作区不匹配');
    const key = JSON.stringify([workspaceId ?? '', sessionId ?? '', kind, slot]);
    return this.store.write(next => {
      const entries = next.workbench ??= [];
      const index = entries.findIndex(item => item.key === key);
      if (kind === 'composer' && data.composerRevision !== undefined && data.composerRevision !== (entries[index]?.revision ?? 0)) {
        if (index !== -1 && JSON.stringify(itemAt(entries, index).value) === JSON.stringify(data.value)) return itemAt(entries, index);
        throw new Error('其他窗口已修改草稿，已保留本地内容，请核对后再发送');
      }
      if (localFile && data.editorRevision !== undefined && data.editorRevision !== (entries[index]?.revision ?? 0)) {
        if (!data.value || !Object.hasOwn(record(data.value), 'draft')) return null;
        throw new Error('文件草稿已经在另一个窗口修改，请先保存当前修改或重新打开文件');
      }
      if (data.value === null) {
        if (index !== -1) entries.splice(index, 1);
        return null;
      }
      const value = record(data.value, '工作台记录');
      if (kind === 'composer') {
        if (typeof value.text !== 'string') throw new Error('草稿正文必须是文本');
        value.references = parseReferences(value.references);
      }
      const entry: WorkbenchRecord = { key, ...(workspaceId !== undefined && { workspaceId }), ...(sessionId !== undefined && { sessionId }), kind, slot, value, revision: next.revision + 1 };
      if (index === -1) entries.push(entry);
      else entries[index] = entry;
      return entry;
    });
  }
  list(): ReturnType<Drafts['expose']>[] {
    return this.store.read().drafts.map(draft => this.expose(draft));
  }
  show(args: unknown): ReturnType<Drafts['expose']> {
    const target = this.identify(record(args));
    const draft = this.store.read().drafts.find(item => sameTarget(item, target));
    return this.expose(draft ?? emptyDraft(target));
  }
  clear(args: unknown): { removed: boolean } {
    const data = record(args);
    const target = this.identify(data);
    return this.store.write(next => {
      const index = next.drafts.findIndex(item => sameTarget(item, target));
      if (index < 0) return { removed: false };
      next.drafts.splice(index, 1);
      return { removed: true };
    });
  }
  async attach(args: unknown, signal: AbortSignal): Promise<ReturnType<Drafts['expose']>> {
    const data = record(args);
    const target = this.identify(data);
    if (target.kind !== 'message') throw new Error('仅消息草稿支持引用');
    const references = await this.validator.validateReferences(data, signal);
    signal.throwIfAborted();
    return this.revise({ ...data, references }, 'attach');
  }
  revise(args: unknown, operation: 'edit' | 'add' | 'set' | 'directive' | 'template' | 'attach' | 'detach' | 'copy'): ReturnType<Drafts['expose']> {
    const data = record(args);
    const target = this.identify(data);
    const { kind } = target;
    return this.store.write(next => {
      const existing = next.drafts.find(item => sameTarget(item, target));
      if (data.version !== undefined && data.version !== (existing?.version ?? 0)) throw new Error('草稿已被其他命令修改，请重新打开');
      if (existing && operation === 'copy') throw new Error('已经有一份草稿，原草稿保留');
      const draft = existing ?? emptyDraft(target);
      if (operation === 'template') {
        if (kind !== 'message' || data.session !== undefined) throw new Error('只能在会话首页选择系统提示词');
        const id = data.template === null || data.template === defaultPromptId ? undefined : string(data.template, '系统提示词 ID');
        if (id && this.prompts.template(id, optionalString(data.language, '语言')).id !== id) throw new Error('未找到系统提示词 ' + id);
        if (draft.template === id) return this.expose(draft);
        setOptionalField(draft, 'template', id);
      } else if (operation === 'directive') {
        if (kind !== 'message' || (data.directive !== 'goal' && data.directive !== null)) throw new Error('消息草稿标记无效');
        const directive = data.directive ?? undefined;
        if (draft.copyFrom && directive) throw new Error('编辑上一条消息时不能设为目标');
        if (draft.directive === directive) return this.expose(draft);
        if (directive && data.session !== undefined) {
          const session = this.sessions.get(target.target);
          if (session.parentId) throw new Error('目标只能在主会话中设置');
          if (session.goal) throw new Error('当前会话已有目标，请用 mokrew goal edit 编辑或用 mokrew goal clear 清除');
        }
        draft.directive = directive;
      } else if (operation === 'copy') {
        const source = this.sessions.get(target.target).turns.findLast(turn => turn.input.source.kind === 'user');
        if (!source) throw new Error('找不到可复制的开轮用户消息');
        if (source.input.directive === 'goal') throw new Error('目标消息请用 mk goal edit 编辑');
        draft.body = source.input.text;
        draft.references = parseReferences(source.input.references);
        draft.copyFrom = { turnId: source.id, requestId: source.input.requestId };
      } else if (operation === 'attach') {
        const refs = parseReferences(data.references);
        draft.references = mergeReferences(draft.references, refs);
      } else if (operation === 'detach') {
        const ids = strings(data.ids, '引用 ID');
        const paths = strings(data.paths, '路径');
        const keys = strings(data.keys, '引用键');
        draft.references = draft.references.filter(item => !keys.includes(referenceKey(item)) && !ids.includes('id' in item ? item.id : referenceKey(item))
          && !('path' in item && item.path && paths.includes(item.path)));
      } else if (operation === 'add') {
        if (typeof data.body !== 'string') throw new Error('草稿正文必须是文本');
        draft.body += (draft.body ? '\n' : '') + data.body;
      } else if (kind === 'message') {
        if (typeof data.body !== 'string') throw new Error('草稿正文必须是文本');
        draft.body = data.body;
      } else {
        const values = operation === 'edit' ? decodeJson(String(data.body ?? '{}'), value=>record(value,'配置')) : record(data.values,'配置');
        const previous = operation === 'set' ? decodeJson(draft.body, record) : {};
        if (kind === 'provider' && 'key' in values) {
          if (typeof values.key !== 'string') throw new Error('API Key 必须是文本');
          const key = values.key.trim();
          setOptionalField(draft, 'secret', key ? this.credentials.put(key) : undefined);
          delete previous.key;
          if (key) delete values.key;
          else values.key = '';
        }
        if (kind === 'settings') this.settings.protect(values);
        draft.body = JSON.stringify({ ...previous, ...values }, null, 2);
      }
      draft.version = next.revision + 1;
      if (kind === 'message' && draft.submission) draft.pendingRequestId = draft.submission.requestId;
      delete draft.submission;
      if (!existing) next.drafts.push(draft);
      return this.expose(draft);
    });
  }

  async submit(args: unknown, signal: AbortSignal): Promise<unknown> {
    const data = record(args);
    const identity = this.identify(data);
    const { kind, target, slot } = identity;
    const requestId = kind === 'message' ? optionalString(data.requestId, '请求 ID') : undefined;
    const draft = this.store.write(next => {
      const saved = next.drafts.find(item => sameTarget(item, identity));
      if (!saved) throw new Error('没有可提交的草稿');
      if (data.steer !== undefined && (kind !== 'message' || !data.session || saved.directive || saved.copyFrom || data.replace)) {
        throw new Error('补充输入需要运行中会话的普通消息草稿');
      }
      if (data.version !== undefined && data.version !== saved.version) throw new Error('草稿版本已变化');
      if (requestId && next.receipts.some(receipt => receipt.requestId === requestId)
        && saved.pendingRequestId !== requestId && saved.submission?.requestId !== requestId) throw new Error('请求 ID 已有回执');
      if (requestId && saved.submission && saved.submission.requestId !== requestId) throw new Error('此草稿已有提交请求，请重试');
      if (requestId && saved.pendingRequestId && saved.pendingRequestId !== requestId) throw new Error('请先确认上一条消息是否已送达');
      saved.submission ??= { version: saved.version, requestId: requestId ?? saved.pendingRequestId ?? randomUUID() };
      if (kind === 'message') saved.submission.submissionId ??= String(saved.version);
      return { ...saved, submission: saved.submission };
    });
    let result: unknown;
    let retainDraft = false;
    if (kind === 'message') {
      const session = target !== 'new' && !target.startsWith('workspace:') ? target : undefined;
      const workspace = target.startsWith('workspace:') ? target.slice('workspace:'.length) : undefined;
      const previous = this.store.read().receipts.find(item => item.requestId === draft.submission.requestId);
      const receipt = previous ?? await this.sessions.submit({ session, workspace,
        text: draft.body, references: draft.references, directive: draft.directive, clientEntry: data.clientEntry,
        template: session ? undefined : draft.template, language: data.language, permissionMode: data.permissionMode,
        requestId: draft.submission.requestId,
        submissionId: draft.submission.submissionId,
        mode: data.steer !== undefined ? 'steer' : data.replace === true ? 'replace' : 'send', turnId: data.steer,
        queueOnly: data.queueOnly === true, commandDraft: { version: draft.version, slot },
        expectedTurnId: draft.copyFrom?.turnId, expectedInputId: draft.copyFrom?.requestId,
      }, undefined, false, data.model === undefined ? undefined : this.models.validateSelection(data.model), signal);
      retainDraft = !!draft.pendingRequestId && receipt.submissionId !== draft.submission?.submissionId;
      result = receipt;
    } else {
      const values = decodeJson(draft.body, record);
      if (kind === 'provider') result = await this.models.setProvider({
        ...values, id: target, key: draft.secret ? this.credentials.get(draft.secret) : values.key === '' ? '' : undefined,
      }, draft.submission.requestId);
      else result = this.settings.apply(values, target, draft.submission.requestId);
    }
    this.store.write(next => {
      if (retainDraft) {
        const pending = next.drafts.find(item => sameTarget(item, identity));
        if (pending?.version === draft.version && pending.submission?.requestId === draft.submission?.requestId) {
          delete pending.submission;
          delete pending.pendingRequestId;
        }
        return;
      }
      next.drafts = next.drafts.filter(item => !sameTarget(item, identity)
        || item.version !== draft.version || item.submission?.requestId !== draft.submission?.requestId);
    });
    return result;
  }
}

export const draftOperations = {
  'workbench.list': owner => owner.workbench(),
  'workbench.save': (owner, args) => owner.saveWorkbench(args),
  'draft.list': owner => owner.list(),
  'draft.show': (owner, args) => owner.show(args),
  'draft.clear': (owner, args) => owner.clear(args),
  'draft.edit': (owner, args) => owner.revise(args, 'edit'),
  'draft.add': (owner, args) => owner.revise(args, 'add'),
  'draft.set': (owner, args) => owner.revise(args, 'set'),
  'draft.directive': (owner, args) => owner.revise(args, 'directive'),
  'draft.template': (owner, args) => owner.revise(args, 'template'),
  'draft.attach': (owner, args, signal) => owner.attach(args, signal),
  'draft.detach': (owner, args) => owner.revise(args, 'detach'),
  'draft.copy': (owner, args) => owner.revise(args, 'copy'),
  'draft.submit': (owner, args, signal) => owner.submit(args, signal),
} satisfies Operations<Drafts>;
