import { randomUUID } from 'node:crypto';
import type { Draft, DraftKind, WorkbenchRecord } from '@mokrew/contracts/schema';
import { optionalString, record, string, strings } from '@mokrew/contracts/schema';
import { parseReferences, referenceKey } from '@mokrew/contracts/references';
import type { Workspaces } from '@mokrew/contracts/catalog';
import type { CredentialEnvironment } from '@mokrew/contracts/environment';
import type { Models } from '@mokrew/growth.models/models';
import type { Operations } from '@mokrew/contracts/operations';
import type { Settings } from '@mokrew/growth.settings/settings';
import type { Sessions } from '@mokrew/growth.sessions/sessions';
import type { Store } from '@mokrew/storage';

const categories = ['message', 'provider', 'settings'];
export class Drafts {
  constructor(readonly store: Store, readonly workspaces: Pick<Workspaces, 'workspace'>,
    readonly sessions: Pick<Sessions, 'get' | 'submit'>, readonly models: Pick<Models, 'setProvider' | 'validateSelection'>,
    readonly settings: Pick<Settings, 'apply' | 'protect'>, private readonly credentials: CredentialEnvironment) {}

  private identify(args: Record<string, unknown>): [kind: DraftKind, target: string] {
    const kind = string(args.kind, '草稿类型') as DraftKind;
    if (!categories.includes(kind)) throw new Error('草稿类型无效');
    if (kind === 'provider') return [kind, string(args.id, 'Provider ID')];
    if (kind === 'settings') return [kind, optionalString(args.scope, '设置范围') ?? 'runtime'];
    if (args.session !== undefined) return [kind, this.sessions.get(string(args.session, '会话')).id];
    if (args.workspace !== undefined) return [kind, 'workspace:' + this.workspaces.workspace(string(args.workspace, '工作区')).id];
    return [kind, 'new'];
  }
  private expose(draft: Draft): Omit<Draft, 'secret'> & { hasKey: boolean } {
    const { secret, ...display } = draft;
    return { ...display, hasKey: Boolean(secret) };
  }
  workbench(): WorkbenchRecord[] { return this.store.read().workbench ?? [] }
  saveWorkbench(args: unknown): WorkbenchRecord | null {
    const data = record(args);
    const kind = data.kind;
    if (kind !== 'composer' && kind !== 'editor' && kind !== 'editors' && kind !== 'tools') throw new Error('工作台记录类型无效');
    const slot = string(data.slot, '工作台记录 ID');
    const reference = optionalString(data.session, '会话');
    const session = reference ? this.sessions.get(reference) : undefined;
    const workspaceId = session ? session.workspaceId : this.workspaces.workspace(string(data.workspace, '工作区')).id;
    if (!workspaceId) throw new Error('会话缺少工作区');
    const key = JSON.stringify([workspaceId, session?.id ?? '', kind, slot]);
    return this.store.write(next => {
      const entries = next.workbench ??= [];
      const index = entries.findIndex(item => item.key === key);
      if (data.value === null) {
        if (index !== -1) entries.splice(index, 1);
        return null;
      }
      const value = record(data.value, '工作台记录');
      if (kind === 'composer') {
        if (typeof value.text !== 'string') throw new Error('草稿正文必须是文本');
        parseReferences(value.references);
      }
      const entry: WorkbenchRecord = { key, workspaceId, sessionId: session?.id, kind, slot, value, revision: next.revision + 1 };
      if (index === -1) entries.push(entry);
      else entries[index] = entry;
      return entry;
    });
  }
  list(): ReturnType<Drafts['expose']>[] {
    return this.store.read().drafts.map(draft => this.expose(draft));
  }
  show(args: unknown): ReturnType<Drafts['expose']> {
    const [kind, target] = this.identify(record(args));
    const draft = this.store.read().drafts.find(item => item.kind === kind && item.target === target);
    return this.expose(draft ?? { kind, target, body: kind === 'message' ? '' : '{}', version: 0, references: [] });
  }
  clear(args: unknown): { removed: boolean } {
    const data = record(args);
    const [kind, target] = this.identify(data);
    return this.store.write(next => {
      const index = next.drafts.findIndex(item => item.kind === kind && item.target === target);
      if (index < 0) return { removed: false };
      next.drafts.splice(index, 1);
      return { removed: true };
    });
  }
  revise(args: unknown, operation: 'edit' | 'add' | 'set' | 'attach' | 'detach' | 'copy'): ReturnType<Drafts['expose']> {
    const data = record(args);
    const [kind, target] = this.identify(data);
    return this.store.write(next => {
      const existing = next.drafts.find(item => item.kind === kind && item.target === target);
      if (data.version !== undefined && data.version !== (existing?.version ?? 0)) throw new Error('草稿已被其他命令修改，请重新打开');
      if (existing && operation === 'copy') throw new Error('已经有一份草稿，原草稿保留');
      const draft: Draft = existing ?? { kind, target, body: kind === 'message' ? '' : '{}', version: 0, references: [] };
      if (operation === 'copy') {
        const source = this.sessions.get(target).turns.findLast(turn => turn.input.source.kind === 'user');
        if (!source) throw new Error('找不到可复制的开轮用户消息');
        draft.body = source.input.text;
        draft.references = [...source.input.references];
        draft.copyFrom = { turnId: source.id, requestId: source.input.requestId };
      } else if (operation === 'attach') {
        const refs = parseReferences(data.references);
        for (const ref of refs) if (ref.kind === 'resource' && !next.resources.some(item => item.id === ref.id)) {
          throw new Error('引用资源不存在 ' + ref.id);
        }
        draft.references = [...new Map([...draft.references, ...refs].map(ref => [referenceKey(ref), ref])).values()];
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
        const values = record(operation === 'edit' ? JSON.parse(String(data.body ?? '{}')) : data.values, '配置');
        const previous = operation === 'set' ? record(JSON.parse(draft.body)) : {};
        if (kind === 'provider' && 'key' in values) {
          if (typeof values.key !== 'string') throw new Error('API Key 必须是文本');
          const key = values.key.trim();
          draft.secret = key ? this.credentials.put(key) : undefined;
          delete previous.key;
          if (key) delete values.key;
          else values.key = '';
        }
        if (kind === 'settings') this.settings.protect(values);
        draft.body = JSON.stringify({ ...previous, ...values }, null, 2);
      }
      draft.version = next.revision + 1;
      delete draft.submission;
      if (!existing) next.drafts.push(draft);
      return this.expose(draft);
    });
  }

  async submit(args: unknown): Promise<unknown> {
    const data = record(args);
    const [kind, target] = this.identify(data);
    const model = kind === 'message' && data.model !== undefined ? this.models.validateSelection(data.model) : undefined;
    const requestId = kind === 'message' ? optionalString(data.requestId, '请求 ID') : undefined;
    const draft = this.store.write(next => {
      const saved = next.drafts.find(item => item.kind === kind && item.target === target);
      if (!saved) throw new Error('没有可提交的草稿');
      if (data.version !== undefined && data.version !== saved.version) throw new Error('草稿版本已变化');
      if (requestId && next.receipts.some(receipt => receipt.requestId === requestId)) throw new Error('请求 ID 已有回执');
      if (requestId && saved.submission && saved.submission.requestId !== requestId) throw new Error('此草稿已有提交请求，请重试');
      saved.submission ??= { version: saved.version, requestId: requestId ?? randomUUID() };
      return saved;
    });
    let result: unknown;
    if (kind === 'message') {
      const session = target !== 'new' && !target.startsWith('workspace:') ? target : undefined;
      const workspace = target.startsWith('workspace:') ? target.slice('workspace:'.length) : undefined;
      result = this.sessions.submit({ session, workspace,
        text: draft.body, references: draft.references, language: data.language, permissionMode: data.permissionMode,
        requestId: draft.submission!.requestId,
        mode: data.replace === true ? 'replace' : 'send',
        commandDraft: { version: draft.version },
        expectedTurnId: draft.copyFrom?.turnId, expectedInputId: draft.copyFrom?.requestId,
      }, undefined, false, model);
    } else {
      const values = record(JSON.parse(draft.body));
      if (kind === 'provider') result = await this.models.setProvider({
        ...values, id: target, key: draft.secret ? this.credentials.get(draft.secret) : values.key === '' ? '' : undefined,
      }, draft.submission!.requestId);
      else result = this.settings.apply(values, target, draft.submission!.requestId);
    }
    this.store.write(next => {
      next.drafts = next.drafts.filter(item => item.kind !== kind || item.target !== target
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
  'draft.attach': (owner, args) => owner.revise(args, 'attach'),
  'draft.detach': (owner, args) => owner.revise(args, 'detach'),
  'draft.copy': (owner, args) => owner.revise(args, 'copy'),
  'draft.submit': (owner, args) => owner.submit(args),
} satisfies Operations<Drafts>;
