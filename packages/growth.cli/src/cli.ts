#!/usr/bin/env node
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { spawnSync } from 'node:child_process';
import { setTimeout as delay } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { installation } from '@mokrew/tree/installation';
import { dataDirectory, storagePaths, clientFor, Host } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { appVersion } from '@mokrew/tree/startup';
import type { ConversationReference } from '@mokrew/contracts/references';
import { resourceReferenceIds } from '@mokrew/contracts/references';
import { errorText, record } from '@mokrew/contracts/schema';
import type { ApprovalRule, Receipt, Session, Turn } from '@mokrew/contracts/schema';

type Value = string | boolean;
interface Option { name: string; description: string; value?: string; repeat?: boolean }
interface Command {
  path: string[];
  usage: string;
  description: string;
  options: Option[];
  run(client: Client, input: Parsed, signal: AbortSignal): Promise<unknown> | unknown;
}
interface Parsed { positional: string[]; flags: Map<string, Value[]> }
const option = (name: string, description: string, value?: string, repeat?: boolean): Option => ({ name, description, value, repeat });
const json = option('json', '输出结构化结果');
const helpOption = option('help', '显示用法');
const stdin = option('from-stdin', '从标准输入读取正文');
const session = option('session', '已有会话 ID', 'id');
const workspace = option('workspace', '已有工作区 ID', 'id');
const name = option('name', '显示名称', 'name');
const template = option('template', '提示词模板 ID', 'id');
const permissionChoices = 'read-only|approval|full';
const permissionMode = option('permission-mode', '新会话权限，默认 read-only', permissionChoices);
const scope = option('scope', '设置范围，默认 runtime', 'scope');
const provider = option('provider', 'Provider ID', 'id');
const replace = option('replace-last', '替换最后一条开轮用户消息');
const attach = option('attach', '引用本地文件或目录，可重复', 'path', true);
const reference = option('resource', '引用已保存的资源，可重复', 'id', true);
const keyStdin = option('key-stdin', '从标准输入读取 API Key，空输入表示无认证');
const providerOptions = [name, option('url', 'API 地址', 'url'), option('protocol', '请求协议', 'protocol'), keyStdin];
const aliases: Record<string, string> = { msg: 'message', ss: 'session', ws: 'workspace', df: 'draft' };

function value(input: Parsed, flag: string): string | undefined {
  const entry = input.flags.get(flag)?.at(-1);
  return typeof entry === 'string' ? entry : undefined;
}
function enabled(input: Parsed, flag: string): boolean { return input.flags.has(flag) }
function repeated(input: Parsed, flag: string): string[] { return (input.flags.get(flag) ?? []).map(String) }
function required(input: Parsed, index = 0, label = '参数'): string {
  const field = input.positional[index];
  if (field === undefined || !field.trim()) throw new Error('需要' + label);
  return field;
}
function bodyOf(input: Parsed, start = 0): string | undefined {
  if (enabled(input, 'from-stdin')) {
    if (input.positional.length > start) throw new Error('正文参数与 --from-stdin 只能选一项');
    return readFileSync(0, 'utf8');
  }
  return input.positional.length > start ? input.positional.slice(start).join(' ') : undefined;
}
function config(input: Parsed): Record<string, unknown> {
  return {
    ...Object.fromEntries(['name', 'url', 'protocol'].flatMap(flag => value(input, flag) === undefined ? [] : [[flag, value(input, flag)]])),
    ...(enabled(input, 'key-stdin') ? { key: readFileSync(0, 'utf8').trim() } : {}),
  };
}
function rpc(path: string, usage: string, description: string, options: Option[],
  params: (input: Parsed) => Record<string, unknown> = () => ({}), action = path.replaceAll(' ', '.')): Command {
  return {
    path: path.split(' '), usage, description, options,
    run: (client, input, signal) => client.call(action, params(input), signal),
  };
}
const byId = (label: string) => (input: Parsed) => ({ id: required(input, 0, label) });
const modelOpts = [
  provider, session, option('thinking', '思考档位或 default', 'level'),
  option('thinking-mode', '思考开关 on、off 或 auto', 'mode'),
  option('thinking-budget', '思考 token 预算', 'tokens'),
];

function references(input: Parsed): ConversationReference[] {
  const local = repeated(input, 'attach').map((reference): ConversationReference => {
    const path = realpathSync(reference);
    const file = statSync(path);
    if (!file.isFile() && !file.isDirectory()) throw new Error('请选择本地文件或目录 ' + reference);
    return { kind: file.isDirectory() ? 'directory' : 'file', path, name: basename(path), workspaceId: value(input, 'workspace') };
  });
  return [...local, ...repeated(input, 'resource').map(id => ({ kind: 'resource' as const, id })),
    ...repeated(input, 'skill').map(id => ({ kind: 'skill' as const, id }))];
}

type QueryResult = { receipt: Receipt; sessionId: string; turn?: Turn };
function pendingApproval(turn?: Turn) {
  if (turn?.status !== 'waiting') return;
  const call = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []).find(tool => tool.state === 'permission');
  const request = call?.authorization;
  if (!call || !request) return;
  return { turnId: turn.id, callId: call.id, approvalId: request.id, tool: call.name, input: call.input,
    targets: request.targets, directoryTargets: request.directoryTargets, once: request.once };
}

async function watchApproval(client: Client, requestId: string, signal: AbortSignal): Promise<QueryResult> {
  for (;;) {
    const status = await client.call<QueryResult>('message.receipt', { requestId }, signal);
    if (pendingApproval(status.turn)) return status;
    await delay(400, undefined, { signal });
  }
}
function progress(client: Client, receipt: Receipt, signal: AbortSignal): () => void {
  if (!process.stderr.isTTY) return () => {};
  const stop = new AbortController();
  const active = AbortSignal.any([signal, stop.signal]);
  let pending = false;
  let seen = '';
  const changed = () => {
    if (pending || active.aborted) return;
    pending = true;
    void client.call<{ output?: { text: string }; tool?: { text: string } }>('message.progress', { id: receipt.requestId }, active)
      .then(({ output, tool }) => {
        const value = (output?.text || tool?.text || '').replace(/[\u0000-\u001f\u007f-\u009f]/g, ' ').trim();
        const width = Math.max(12, Math.floor((process.stderr.columns ?? 80) / 2) - 3);
        const tail = Array.from(value).slice(-width).join('');
        if (!active.aborted && seen !== tail) {
          seen = tail;
          process.stderr.write('\r\x1b[2K' + (tail ? '… ' + tail : ''));
        }
      })
      .catch(() => undefined)
      .finally(() => { pending = false });
  };
  void client.subscribe(changed, active).catch(() => undefined);
  return () => {
    stop.abort();
    if (seen) process.stderr.write('\r\x1b[2K');
  };
}
async function waitReply(client: Client, receipt: Receipt, input: Parsed, signal: AbortSignal): Promise<unknown> {
  if (enabled(input, 'queue')) return receipt;
  let outcome: QueryResult;
  const stop = enabled(input, 'json') ? () => {} : progress(client, receipt, signal);
  const abort = new AbortController();
  const waiting = AbortSignal.any([signal, abort.signal]);
  try {
    outcome = await Promise.race([
      client.call<QueryResult>('message.wait', { requestId: receipt.requestId }, waiting),
      watchApproval(client, receipt.requestId, waiting),
    ]);
  } finally { abort.abort(); stop() }
  const approval = pendingApproval(outcome.turn);
  if (approval) return { ...outcome, approval };
  const resourceIds = new Set(outcome.turn?.steps.flatMap(step => step.kind === 'assistant'
    ? step.tools.flatMap(call => call.result?.resources ?? []) : resourceReferenceIds(step.input.references)) ?? []);
  for (const id of resourceReferenceIds(outcome.turn?.input.references ?? [])) resourceIds.add(id);
  const resources = await Promise.all([...resourceIds].map(id => client.call('resource.describe', { id }, signal)));
  return { ...outcome, resources };
}

const language = option('language', '新会话的 Tasker 语言', 'zh-CN|en-US');
const skillReference = option('skill', '本轮必用技能 ID', 'id', true);

const message: Command = {
  path: ['message', 'send'], usage: '[正文]', description: '发送、补充当前轮或替换开轮消息',
  options: [stdin, session, workspace, attach, reference, template, replace, permissionMode, language, skillReference,
    option('steer', '将输入追加到当前活动轮次'), option('queue', '受理后立即返回'), option('request-id', '用于重试的请求 ID', 'id')],
  async run(client, input, signal) {
    const target = value(input, 'session');
    const permission = value(input, 'permission-mode');
    const steering = enabled(input, 'steer');
    const replacing = enabled(input, 'replace-last');
    if (steering && replacing) throw new Error('--steer 与 --replace-last 互斥');
    if ((steering || replacing) && !target) throw new Error('此操作需要 --session <id>');
    if (target && permission !== undefined) throw new Error('修改已有会话的权限请使用 session permission');
    const requestId = value(input, 'request-id');
    if (requestId) {
      const observed = await client.call<QueryResult | null>('message.receipt', { requestId, optional: true }, signal);
      if (observed) return waitReply(client, observed.receipt, input, signal);
    }
    const turn = steering ? (await client.call<{ activeTurnId?: string }>('session.show', { session: target }, signal)).activeTurnId : undefined;
    if (steering && !turn) throw new Error('此会话没有活动轮次');
    const receipt = await client.call<Receipt>('message.send', {
      session: target, workspace: value(input, 'workspace'), text: bodyOf(input),
      template: value(input, 'template'), language: value(input, 'language'), references: references(input), permissionMode: permission,
      mode: steering ? 'steer' : replacing ? 'replace' : 'send', turnId: turn, requestId,
    }, signal);
    return waitReply(client, receipt, input, signal);
  },
};

const approvalResolve: Command = {
  path: ['approval', 'resolve'], usage: '<session-id> <turn-id> <call-id> <approval-id> <allow|deny> [file|directory|operation] [session|workspace]',
  description: '处理待授权操作并继续会话。一次性确认直接使用 allow 或 deny。', options: [],
  async run(client, input, signal) {
    const sessionId = required(input, 0, '会话 ID');
    const turnId = required(input, 1, '轮次 ID');
    const callId = required(input, 2, '工具调用 ID');
    const approvalId = required(input, 3, '授权请求 ID');
    const decision = required(input, 4, '授权决定');
    const session = await client.call<Session>('session.show', { id: sessionId }, signal);
    const turn = session.turns.find(item => item.id === turnId);
    if (!turn) throw new Error('找不到授权请求所在轮次');
    const save = decision === 'allow' && !pendingApproval(turn)?.once;
    const target = save ? required(input, 5, '对象类型') : undefined;
    const scope = save ? required(input, 6, '授权范围') : undefined;
    await client.call('approval.resolve', { sessionId, turnId, callId, approvalId, decision, target, scope }, signal);
    const { receipt } = await client.call<QueryResult>('message.receipt', { requestId: turn.input.requestId }, signal);
    return waitReply(client, receipt, input, signal);
  },
};

function editBody(start: number, kind: string): Command['run'] {
  return async (client, input, signal) => {
    const args = draftTarget(input, kind);
    const current = await client.call<{ body: string; version: number }>('draft.show', args, signal);
    let body = bodyOf(input, start);
    if (body === undefined) {
      if (!process.stdin.isTTY) throw new Error('请传入正文参数或 --from-stdin');
      const drafts = join(storagePaths().tmp, 'drafts');
      mkdirSync(drafts, { recursive: true, mode: 0o700 });
      const temp = mkdtempSync(join(drafts, 'edit-'));
      try {
        const path = join(temp, kind === 'message' ? 'message.txt' : 'settings.json');
        writeFileSync(path, current.body, { mode: 0o600 });
        const editor = process.env.EDITOR || 'vi';
        const stdio = enabled(input, 'json') ? [0, 2, 2] as [number, number, number] : 'inherit';
        const result = process.platform === 'win32'
          ? spawnSync(editor, [path], { stdio })
          : spawnSync(process.env.SHELL || '/bin/sh', ['-c', editor + ' "$1"', 'mokrew-editor', path], { stdio });
        if (result.error) throw result.error;
        if (result.status !== 0) throw new Error('编辑器未成功保存，草稿保留');
        body = readFileSync(path, 'utf8');
      } finally { rmSync(temp, { recursive: true, force: true }) }
    }
    return client.call('draft.edit', { ...args, version: current.version, body }, signal);
  };
}
function draftTarget(input: Parsed, kind: string) {
  return {
    kind, session: value(input, 'session'), workspace: value(input, 'workspace'),
    id: kind === 'provider' ? required(input, 0, 'Provider ID') : undefined, scope: value(input, 'scope'),
  };
}

const commands: Command[] = [
  message,
  rpc('session new', '', '新建会话', [workspace, template, name, permissionMode, language],
    input => ({ workspace: value(input, 'workspace'), name: value(input, 'name'),
      template: value(input, 'template'), language: value(input, 'language'), permissionMode: value(input, 'permission-mode') })),
  ...['list', 'tree'].map(command => rpc('session ' + command, '', command === 'tree' ? '显示会话树' : '列出未归档会话', [])),
  rpc('session show', '<id>', '查看会话、消息和附件', [], byId('会话')),
  rpc('session rename', '<id> <name>', '重命名会话', [], input => ({ id: required(input), name: required(input, 1, '新名称') })),
  rpc('session permission', '<id> <' + permissionChoices + '>', '设置会话的 Agent 权限', [],
    input => ({ id: required(input, 0, '会话'), mode: required(input, 1, '权限模式') }), 'session.permissionMode'),
  rpc('session stop', '<id>', '停止当前轮', [], byId('会话')),
  { path: ['approval', 'pending'], usage: '[session-id]', description: '查看待授权操作、范围和请求 ID', options: [],
    async run(client, input, signal) {
      const id = input.positional[0];
      const sessions = id
        ? [await client.call<Session>('session.show', { id }, signal)]
        : await client.call<Session[]>('session.list', {}, signal);
      return { pending: sessions.flatMap(session => {
        const approval = pendingApproval(session.turns.find(turn => turn.id === session.activeTurnId));
        return approval ? [{ sessionId: session.id, sessionName: session.name, ...approval }] : [];
      }) };
    } },
  approvalResolve,
  { path: ['approval', 'list'], usage: '', description: '查看已经保存的授权', options: [],
    async run(client, _input, signal) {
      const { approvals } = await client.call<{ approvals: ApprovalRule[] }>('runtime.snapshot', {}, signal);
      return { approvals };
    } },
  rpc('approval revoke', '<id>', '撤销已经保存的授权', [], byId('授权条目 ID')),
  rpc('session archive list', '', '列出已归档会话', []),
  ...Object.entries({ add: '归档会话', show: '查看归档会话', restore: '还原归档会话', delete: '永久删除已归档会话' })
    .map(([command, description]) => rpc('session archive ' + command, '<id>', description, [], byId('会话'))),
  rpc('workspace list', '', '列出工作区', []),
  rpc('workspace show', '<id>', '查看工作区', [], byId('工作区')),
  rpc('workspace add', '<path>', '登记真实工作区', [option('name', '用于查询的工作区别名', 'name')],
    input => ({ path: required(input, 0, '目录'), name: value(input, 'name') })),
  rpc('workspace delete', '<id>', '移除工作区登记', [], byId('工作区')),
  rpc('provider list', '', '列出已配置 Provider', []),
  rpc('provider catalog', '', '列出内置提供商和可选协议', []),
  rpc('provider show', '<id>', '查看 Provider 和本地模型目录', [], byId('Provider')),
  rpc('provider use', '<id>', '设置当前提供商', [], byId('提供商')),
  rpc('provider test', '<id>', '发送一条测试消息', [option('model', '用于测试的模型 ID', 'id')],
    input => ({ id: required(input, 0, 'Provider'), modelId: value(input, 'model') })),
  rpc('provider check', '<id>', '发送一条测试消息', [option('model', '用于测试的模型 ID', 'id')],
    input => ({ id: required(input, 0, 'Provider'), modelId: value(input, 'model') })),
  rpc('provider set', '<id>', '保存连接配置', [...providerOptions, option('preset', '内置提供商 ID', 'id'),
    option('model', '手填模型 ID', 'id')], input => ({
    id: required(input), ...config(input), presetId: value(input, 'preset'), modelId: value(input, 'model'),
  })),
  rpc('model list', '', '列出模型', [provider], input => ({ provider: value(input, 'provider') })),
  rpc('model add', '<model>', '在指定提供商下添加模型', [provider],
    input => ({ modelId: required(input), provider: value(input, 'provider') })),
  rpc('model show', '<model>', '查看模型和能力', [provider], input => ({ id: required(input), provider: value(input, 'provider') })),
  rpc('model use', '<model>', '选择模型及可选思考项', modelOpts, input => ({
    modelId: required(input), provider: value(input, 'provider'), session: value(input, 'session'),
    thinking: { level: value(input, 'thinking'), mode: value(input, 'thinking-mode'),
      budget: value(input, 'thinking-budget') === undefined ? undefined : Number(value(input, 'thinking-budget')) },
  })),
  rpc('template list', '', '列出模板', []),
  rpc('template show', '<id>', '读取模板', [], byId('模板')),
  rpc('template remove', '<id>', '删除模板', [], byId('模板')),
  rpc('template save', '<id> [正文]', '保存系统提示词模板',
    [stdin, name, option('purpose', '用途', 'text'), option('category', '模板分类', 'name'), option('tag', '模板标签，可重复', 'tag', true),
      option('clear-tags', '清除已有标签')],
    input => ({ id: required(input), body: bodyOf(input, 1), name: value(input, 'name'), purpose: value(input, 'purpose'),
      category: value(input, 'category'),
      tags: enabled(input, 'tag') || enabled(input, 'clear-tags') ? repeated(input, 'tag') : undefined })),
  rpc('skill list', '', '列出适用技能', [workspace], input => ({ workspace: value(input, 'workspace') })),
  rpc('skill show', '<id>', '读取技能正文', [workspace], input => ({ id: required(input), workspace: value(input, 'workspace') })),
  rpc('settings get', '[key]', '查看实际设置', [scope], input => ({ key: input.positional[0], scope: value(input, 'scope') })),
  rpc('settings set', '[json]', '保存运行端设置', [scope, stdin],
    input => ({ scope: value(input, 'scope'), values: record(JSON.parse(bodyOf(input) ?? '{}')) })),
  rpc('environment list', '', '查看运行端环境及生效程序', [workspace], input => ({ workspace: value(input, 'workspace') })),
  rpc('environment refresh', '', '重新检测运行端环境', [workspace], input => ({ workspace: value(input, 'workspace') })),
  rpc('environment register', '<kind> <path>', '登记自动检测未覆盖的程序', [], input => ({
    kind: required(input, 0, '程序类型'), path: required(input, 1, '程序路径'),
  })),
  rpc('environment remove', '<kind> <path>', '移除手动登记的程序', [], input => ({
    kind: required(input, 0, '程序类型'), path: required(input, 1, '程序路径'),
  })),
  rpc('environment default', '<kind> <path>', '设置该类程序的默认值', [workspace], input => ({
    kind: required(input, 0, '程序类型'), path: required(input, 1, '程序路径'), workspace: value(input, 'workspace'),
  })),
  rpc('environment auto', '<kind>', '恢复自动或继承的程序选择', [workspace], input => ({
    kind: required(input, 0, '程序类型'), path: null, workspace: value(input, 'workspace'),
  }), 'environment.default'),
  rpc('status', '', '查看运行状态', [], undefined, 'runtime.status'),
  { path: ['version'], usage: '', description: '显示版本', options: [], run: () => appVersion },
  { path: ['tui'], usage: '', description: '打开交互式终端工作台', options: [], run: async () => {
    if (!process.stdin.isTTY || !process.stdout.isTTY) throw new Error('请在交互式终端运行 tui');
    const path = installation().launcher('tui');
    const { runTui } = await import(pathToFileURL(path).href) as { runTui(): Promise<void> };
    await runTui();
  } },
  { path: ['serve'], usage: '', description: '在本机启动无界面运行端与 Web', options: [
    option('host', '监听地址，默认 127.0.0.1', 'address'), option('port', '端口，默认 4321', 'number'),
    option('cert', '可选 TLS 证书', 'path'), option('tls-key', '可选 TLS 私钥', 'path'),
  ], run: () => undefined },
  ...['zsh', 'bash'].map(shell => ({ path: ['completion', shell], usage: '', description: '输出 ' + shell + ' 补全脚本',
    options: [], run: () => completionScript(shell) })),
  rpc('draft list', '', '列出草稿目标', []),
];

const messageDraft = [session, workspace];
for (const [kind, start, options] of [
  ['message', 0, messageDraft], ['provider', 1, []], ['settings', 0, [scope]],
] as const) {
  const path = 'draft ' + kind + ' ';
  const id = kind === 'provider' ? '<id> ' : '';
  commands.push(
    rpc(path + 'show', id.trim(), '查看草稿', [...options], input => draftTarget(input, kind), 'draft.show'),
    rpc(path + 'clear', id.trim(), '清除目标草稿', [...options], input => draftTarget(input, kind), 'draft.clear'),
    { path: (path + 'edit').split(' '), usage: id + '[正文]', description: '编辑草稿正文或打开 $EDITOR',
      options: [...options, stdin], run: editBody(start, kind) },
  );
}
commands.push(
  rpc('draft message add', '[正文]', '向草稿追加正文', [...messageDraft, stdin],
    input => ({ ...draftTarget(input, 'message'), body: bodyOf(input) }), 'draft.add'),
  rpc('draft message copy-last', '', '复制最近的开轮用户消息', [session],
    input => ({ ...draftTarget(input, 'message'), session: value(input, 'session') ?? required(input, 0, '会话') }), 'draft.copy'),
  rpc('draft message attach', '', '添加文件、资源或技能引用', [...messageDraft, attach, reference, skillReference],
    input => ({ ...draftTarget(input, 'message'), references: references(input) }), 'draft.attach'),
  rpc('draft message detach', '<path-or-id> ...', '移除本地路径、资源或技能引用', messageDraft, input => {
    const ids = [required(input), ...input.positional.slice(1)];
    const paths = ids.map(id => {
      try { return realpathSync(id) } catch { return resolve(id) }
    });
    return { ...draftTarget(input, 'message'), ids, paths };
  }, 'draft.detach'),
  { path: ['draft', 'message', 'send'], usage: '', description: '提交消息草稿', options: [...messageDraft, replace, language, option('queue', '受理后立即返回')],
    async run(client, input, signal) {
      const receipt = await client.call<Receipt>('draft.submit', {
        ...draftTarget(input, 'message'), replace: enabled(input, 'replace-last'), language: value(input, 'language'),
      }, signal);
      return waitReply(client, receipt, input, signal);
    } },
  rpc('draft provider set', '<id>', '分次保存 Provider 配置', providerOptions,
    input => ({ ...draftTarget(input, 'provider'), values: config(input) }), 'draft.set'),
  rpc('draft provider apply', '<id>', '提交 Provider 草稿', [], input => draftTarget(input, 'provider'), 'draft.submit'),
  rpc('draft settings set', '[json]', '追加运行端设置', [scope, stdin],
    input => ({ ...draftTarget(input, 'settings'), values: record(JSON.parse(bodyOf(input) ?? '{}')) }), 'draft.set'),
  rpc('draft settings apply', '', '提交设置草稿', [scope], input => draftTarget(input, 'settings'), 'draft.submit'),
);

function normalizeCommand(path: string[]): string[] { return path.map(token => aliases[token] ?? token) }
function recognize(args: string[]): Command | undefined {
  const full = normalizeCommand(args);
  return commands.filter(command => command.path.every((part, i) => full[i] === part))
    .sort((a, b) => b.path.length - a.path.length)[0];
}
function parse(raw: string[], options: Option[]): Parsed {
  const flags = new Map<string, Value[]>();
  const positional: string[] = [];
  let finished = false;
  for (let i = 0; i < raw.length; i += 1) {
    const term = raw[i]!;
    if (term === '--' && !finished) { finished = true; continue }
    if (!finished && term.startsWith('--')) {
      const [flag, ...extra] = term.slice(2).split('=');
      const declaration = options.find(option => option.name === flag);
      if (!declaration) throw new Error('未知选项 --' + flag);
      if (!declaration.repeat && flags.has(declaration.name)) throw new Error('重复选项 --' + declaration.name);
      let arg: Value = true;
      if (declaration.value) {
        if (!extra.length && (raw[i + 1] === undefined || raw[i + 1]!.startsWith('--'))) throw new Error('需要 --' + flag + ' 的值');
        arg = extra.length ? extra.join('=') : raw[++i]!;
      } else if (extra.length) throw new Error('选项 --' + flag + ' 无需值');
      flags.set(declaration.name, [...(flags.get(declaration.name) ?? []), arg]);
    } else positional.push(term);
  }
  return { flags, positional };
}
function help(prefix: string[], command?: Command): string {
  if (command) {
    return [
      `用法 mokrew ${command.path.join(' ')} ${command.usage}`.trimEnd(),
      command.description, '',
      ...command.options.concat(json, helpOption).map(option => ('  --' + option.name + (option.value ? ' <' + option.value + '>' : '')).padEnd(35) + option.description),
      '', '例 mokrew ' + command.path.join(' ') + (command.usage ? ' ' + command.usage : ''),
    ].join('\n');
  }
  const name = normalizeCommand(prefix);
  const choices = commands.filter(command => name.every((part, i) => command.path[i] === part));
  const examples: Record<string, string> = {
    message: 'message send "整理这份报告" --session <id>',
    session: 'session new --workspace <id>',
    workspace: 'workspace add "/path/to/workspace"',
    provider: 'provider set my-provider --url https://api.example.com/v1 --protocol openai-chat --key-stdin',
    model: 'model use <model-id> --provider my-provider',
    template: 'template save notes "请按主题整理笔记" --name Notes',
    skill: 'skill list --workspace <id>',
    settings: 'settings get --scope runtime',
    draft: 'draft message add "补充背景" --session <id>',
    completion: 'completion zsh',
    approval: 'approval pending [会话 ID]',
  };
  const group = name[0] ?? 'message';
  return ['用法 mokrew ' + (name.length ? name.join(' ') + ' <子命令>' : '<命令>'),
    '', ...choices.map(command => (command.path.join(' ') + (command.usage ? ' ' + command.usage : '')).padEnd(37) + ' ' + command.description),
    '', '例 mokrew ' + (examples[group] ?? group),
    '', '简写 mk，msg，ss，ws，df。用 --help 查看选项。'].join('\n');
}
function completions(args: string[]): string[] {
  const partial = args.at(-1) ?? '';
  const leading = args.slice(0, Math.max(0, args.length - 1));
  const path = normalizeCommand(leading.filter(token => !token.startsWith('--')));
  const command = recognize(path);
  if (command) {
    const last = leading.at(-1);
    if (command.options.some(option => option.value && '--' + option.name === last)) return [];
    if (partial && !partial.startsWith('--')) return [];
    return [...command.options, json, helpOption].map(entry => '--' + entry.name).filter(entry => entry.startsWith(partial));
  }
  const possible = commands.flatMap(command => path.every((segment, i) => command.path[i] === segment) && command.path[path.length]
    ? [command.path[path.length]!] : []);
  for (const candidate of [...possible]) {
    for (const [short, full] of Object.entries(aliases)) if (candidate === full) possible.push(short);
  }
  return [...new Set(possible)].filter(entry => entry.startsWith(partial)).sort();
}
function completionScript(shell: string): string {
  if (shell === 'bash') return [
    '_mokrew_complete() {',
    '  local item',
    '  COMPREPLY=()',
    '  while IFS= read -r item; do',
    '    COMPREPLY+=("$item")',
    '  done < <("$@{COMP_WORDS[0]}" __complete "$@{COMP_WORDS[@]:1:COMP_CWORD}")',
    '}',
    'complete -F _mokrew_complete mokrew mk',
  ].join('\n').replaceAll('$@{', '$' + '{');
  return [
    '_mokrew_complete() {',
    '  local -a items parts',
    '  parts=("$@{(@)words[2,CURRENT]}")',
    '  items=("$@{(@f)$("$words[1]" __complete "$@{parts[@]}")}")',
    '  compadd -- "$@{items[@]}"',
    '}',
    'compdef _mokrew_complete mokrew mk',
  ].join('\n').replaceAll('$@{', '$' + '{');
}

function concise(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value !== 'object') return String(value);
  if (Array.isArray(value)) {
    if (!value.length) return '（空）';
    return value.map(item => {
      if (!item || typeof item !== 'object') return String(item);
      const row = record(item);
      return [row.id, row.name ?? row.label, row.path, row.status].filter(item => typeof item === 'string').join('  ') || JSON.stringify(item);
    }).join('\n');
  }
  const row = record(value);
  if (row.turn && row.receipt) {
    const turn = row.turn as Turn;
    const replies = turn.steps.flatMap(step => step.kind === 'assistant' && step.text ? [step.text] : []);
    const paths = Array.isArray(row.resources) ? row.resources.map(item => record(item).path).filter(Boolean) : [];
    const approval = pendingApproval(turn);
    const approvalLines = approval ? [
      '等待授权 · ' + approval.tool,
      ...approval.targets.map(target => '  ' + (target.label ?? target.value)),
      '使用 mokrew approval pending ' + String(row.sessionId) + ' 查看请求，或执行 mokrew approval resolve --help。',
    ] : [];
    return [
      ...replies, turn.error,
      '会话 ' + row.sessionId + ' · ' + (approval ? '等待授权' : turn.status),
      ...approvalLines,
      ...paths,
    ].filter(Boolean).join('\n');
  }
  return JSON.stringify(value, null, 2);
}
function output(value: unknown, structured: boolean): void {
  const text = structured ? JSON.stringify(value ?? null) : concise(value);
  if (text) process.stdout.write(text + '\n');
}
function outcomeCode(value: unknown): number {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return 0;
  const data = record(value);
  if (data.receipt && record(data.receipt).state === 'failed') return 1;
  return 0;
}

async function main(args: string[]): Promise<number> {
  if (args[0] === '__complete') {
    process.stdout.write(completions(args.slice(1)).join('\n') + '\n');
    return 0;
  }
  const command = recognize(args);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    output(help(args.filter(part => part !== '--help' && part !== '-h'), command), false);
    return 0;
  }
  if (!command) {
    output(help(args), false);
    return 1;
  }
  const input = parse(args.slice(command.path.length), [...command.options, json, helpOption]);
  const structured = enabled(input, 'json');
  if (command.path[0] === 'version' || command.path[0] === 'completion' || command.path[0] === 'tui') {
    if (command.path[0] === 'tui' && (structured || input.positional.length)) throw new Error('用法为 mokrew tui');
    const unavailable = async () => { throw new Error('命令无需运行端') };
    const unused = { call: unavailable, subscribe: unavailable, close: async () => {} };
    output(await command.run(unused, input, new AbortController().signal), structured);
    return 0;
  }
  const controller = new AbortController();
  const interrupt = () => controller.abort(new Error('请求已取消'));
  process.once('SIGINT', interrupt);
  process.once('SIGTERM', interrupt);
  try {
    if (command.path[0] === 'serve') {
      const port = Number(value(input, 'port') ?? 4321);
      if (!Number.isSafeInteger(port) || port < 0 || port > 65535) throw new Error('端口号无效');
      const host = await Host.open(dataDirectory(), {
        host: value(input, 'host'), port, cert: value(input, 'cert'), key: value(input, 'tls-key'),
      });
      try {
        output({ state: 'ready', url: host.address.url, pid: process.pid }, structured);
        if (!controller.signal.aborted) await new Promise<void>(resolve => controller.signal.addEventListener('abort', () => resolve(), { once: true }));
      } finally { await host.close() }
      return 0;
    }
    const client = await clientFor();
    try {
      const result = await command.run(client, input, controller.signal);
      output(result, structured);
      return outcomeCode(result);
    } finally { await client.close() }
  } finally {
    process.removeListener('SIGINT', interrupt);
    process.removeListener('SIGTERM', interrupt);
  }
}

const argv = process.argv.slice(2);
try {
  process.exitCode = await main(argv);
} catch (error) {
  if (argv.includes('--json')) output({ state: 'failed', error: errorText(error) }, true);
  process.stderr.write(errorText(error) + '\n');
  process.exitCode = 1;
}
