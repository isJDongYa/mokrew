#!/usr/bin/env node
import { pathToFileURL } from 'node:url';
import { createHash } from 'node:crypto';
import type { AccountStatus } from '@mokrew/contracts/account';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
import { errorText } from '@mokrew/contracts/schema';
import { installation } from '@mokrew/tree/installation';
import { appVersion } from '@mokrew/tree/startup';
import { connect, connectLocal, dataDirectory } from '@mokrew/tree/transport';
import type { Client } from '@mokrew/tree/transport';
import { runRuntimeService, runSshRuntime, sshAskpass, startService, stopService } from '@mokrew/tree/runtime-service';
import type { RuntimeConnection, RuntimeMode } from '@mokrew/contracts/server';
import { commands, savedApprovals, value } from './commands.js';
import type { Input } from './commands.js';
import { Context } from './context.js';
import { pendingApprovals, progressLabels, safeTerminal, sessionStatus } from './conversation.js';
import type { Result } from './conversation.js';
import { Profile } from './profile.js';
import { connectSsh } from './remote.js';
import { terminalContext } from './terminal-context.js';
import { accountLabel, signIn, signOut } from './account.js';

type Command = typeof commands[number];

const aliases = new Map([['ws', 'workspace'], ['ss', 'session'], ['msg', 'message'], ['ref', 'reference']]);
const sessionAliases = new Map([['ct', 'content'], ['perm', 'permission']]);

function canonical(args: string[]): string[] {
  const [group, action, ...rest] = args;
  if (!group) return [];
  const first = aliases.get(group) ?? group;
  if (action === undefined) return [first];
  return [first, first === 'session' ? sessionAliases.get(action) ?? action : action, ...rest];
}

function matches(path: string[], args: string[]) {
  return path.every((part, index) => part === args[index]);
}

function findCommand(args: string[]) {
  return commands.filter(command => matches(command.path, args))
    .reduce<Command | undefined>((longest, command) => !longest || longest.path.length < command.path.length ? command : longest, undefined);
}

function usage(command: Command) {
  return ['mokrew', ...command.path, command.usage].filter(Boolean).join(' ');
}

function help(path: string[]) {
  const entries = commands.filter(command => matches(path, command.path));
  if (!entries.length) throw new Error('未知命令 ' + path.join(' '));
  if (!path.length) {
    return [
      '用法  mokrew <命令> [参数]',
      '',
      '  start       在后台启动本机运行端',
      '  stop        停止本机运行端',
      '  connect     通过本机运行端连接 SSH 主机',
      '  disconnect  断开远程连接并切回本机',
      '  login       在官网授权登录墨伴账号',
      '  logout      退出本机的墨伴账号',
      '  status      查看当前工作区、会话、草稿、授权和模型状态',
      '  workspace   管理和切换工作区',
      '  session     切换或归档会话、查看内容、设置权限、模型和思考档位',
      '  goal        标记或取消目标草稿，管理已提交的目标',
      '  archive     列出、还原或删除归档会话',
      '  message     编辑及发送草稿',
      '  reference   管理草稿中的文件、目录和技能引用（ref）',
      '  skill       列出可引用的技能',
      '  provider    连接和切换提供商',
      '  approval    处理当前会话的授权',
      '  terminal    管理或接入外部终端',
      '  version     显示版本',
      '  tui         打开交互式终端工作台',
      '',
      '运行 mokrew <命令> --help 查看用法。列表可用显示的序号或稳定 ID 选择。',
      '别名  mk、ws、ss、msg、ref、session ct、ss perm',
    ].join('\n');
  }
  return entries.flatMap(command => [
    usage(command) + '  ' + command.description,
    ...command.options.map(option => '  --' + option.name + (option.value ? ' <' + option.value + '>' : '') + '  ' + option.description),
    ...(['message send', 'session use', 'session wait', 'session retry'].includes(command.path.join(' '))
      ? ['  Esc 或 Ctrl+C 退出等待，保留待处理请求。session use 切回会话时会自动恢复授权提示。', '  使用 --json 或重定向时，可通过 mokrew approval pending 查看授权请求。'] : []),
  ]).concat('', '  --json  输出结构化结果').join('\n');
}

function parse(command: Command, args: string[]): Input {
  const positional: string[] = [];
  const flags = new Map<string, string | true>();
  let readFlags = true;
  for (let index = 0; index < args.length; index++) {
    const arg = args[index]!;
    if (readFlags && arg === '--') {
      readFlags = false;
    } else if (readFlags && arg.startsWith('--')) {
      const equal = arg.indexOf('=');
      const name = equal < 0 ? arg.slice(2) : arg.slice(2, equal);
      const option = command.options.find(option => option.name === name);
      if (!option && name !== 'json') throw new Error('未知选项 --' + name);
      if (flags.has(name)) throw new Error('选项重复 --' + name);
      if (option?.value) {
        const text = equal < 0 ? args[++index] : arg.slice(equal + 1);
        if (!text || (equal < 0 && text.startsWith('--'))) throw new Error('--' + name + ' 需要参数');
        flags.set(name, text);
      } else {
        if (equal >= 0) throw new Error('--' + name + ' 无需参数');
        flags.set(name, true);
      }
    } else {
      positional.push(arg);
    }
  }
  const [min, max] = command.arity;
  if (positional.length < min || positional.length > max) throw new Error('用法  ' + usage(command));
  return { positional, flags, json: flags.has('json') };
}

function emit(result: Result, json = false) {
  if (json) process.stdout.write(JSON.stringify(result.data ?? null) + '\n');
  else {
    if (result.text) process.stdout.write(safeTerminal(result.text) + '\n');
    if (result.notice) process.stderr.write(safeTerminal(result.notice) + '\n');
  }
  return result.exit ?? 0;
}

interface RuntimeIdentity {
  pid: number;
  version: string;
  tree: string;
  boot: string;
  state: 'ready';
  mode?: RuntimeMode;
  url?: string;
  directory?: string;
}

const modeLabels: Record<RuntimeMode, string> = { desktop: '随桌面退出', tui: '随 TUI 退出', persistent: '常驻' };
const unavailable = () => new Error('本机运行端未启动，请先运行 mokrew start');

async function status(client: Client, profile: Profile, signal: AbortSignal, target?: RuntimeConnection['target'],
  local?: RuntimeIdentity, accountStatus?: AccountStatus): Promise<Result> {
  const remote = Boolean(target || process.env.MOKREW_RUNTIME_URL);
  const connection = remote ? 'remote' : 'local';
  const endpoint = target ? '远程 · ' + target.host : remote ? '远程' : '本机';
  try {
    const identity = await client.call<RuntimeIdentity>('runtime.status', {}, signal);
    const context = await Context.open(client, profile, signal, remote);
    const current = context.modelContext();
    const activity = { ...sessionStatus(context.session, context.snapshot), permission: context.permission() };
    const draftAvailable = context.workspace && (context.session || context.snapshot.available.homeDraftSlots);
    const draft = draftAvailable ? await context.draft() : undefined;
    const composer = draft ? { directive: draft.directive, characters: Array.from(draft.body).length,
      references: draft.references.length, version: draft.version } : null;
    const connectionPending = approvalForSession(context.snapshot, context.session)?.connection;
    const approvals = { pending: pendingApprovals(context.session).length + Number(Boolean(connectionPending)), saved: savedApprovals(context).length };
    const effort = (selected?: typeof current.selection | null) => {
      const thinking = selected?.thinking;
      return thinking?.level ?? thinking?.mode ?? (thinking?.budget === undefined ? 'default' : String(thinking.budget));
    };
    const { session, workspace } = context;
    const account = target ? accountStatus : context.snapshot.account;
    const url = target ? local?.url : remote ? process.env.MOKREW_RUNTIME_URL : identity.url;
    const runtime = { connection, online: true, pid: identity.pid, tree: identity.tree, boot: identity.boot,
      version: identity.version, mode: identity.mode, url, directory: identity.directory, ...(target && { host: target.host }) };
    const data = {
      ...identity, runtime, workspace: workspace ?? null,
      account: account ? { state: account.state, profile: account.profile } : null,
      session: session ? { id: session.id, name: session.name, ...activity } : { id: null, ...activity },
      provider: current.provider ? { id: current.provider.id, name: current.provider.name } : null,
      selection: current.selection ?? null, approvals, draft: composer,
    };
    const lines = [
      '运行端  ' + endpoint + ' · 已连接 · PID ' + identity.pid + (identity.mode ? ' · ' + modeLabels[identity.mode] : ''),
      ...(local?.mode ? ['本机服务  ' + modeLabels[local.mode]] : []),
      '墨伴账号  ' + accountLabel(account),
      ...(url ? ['访问地址  ' + url] : []),
      ...(identity.directory ? ['数据目录  ' + identity.directory] : []),
      '工作区  ' + (workspace ? workspace.name + ' (' + workspace.id + ')' + (workspace.path ? '  ' + workspace.path : '') : '未选择'),
      '会话  ' + (session ? session.name + ' (' + session.id + ')' : '会话首页'),
      '执行  ' + progressLabels[activity.state] + (activity.turn ? ' · 第 ' + activity.turn + ' 轮' : '')
        + (activity.queued ? ' · 排队 ' + activity.queued : ''),
      '提供商  ' + (current.provider?.name ?? '未选择'),
      '模型  ' + (current.model?.id ?? '未选择'),
      '思考  ' + (current.model ? effort(current.selection) : '未选择'),
      '权限  ' + activity.permission,
      '授权  待处理 ' + approvals.pending + ' · 已保存 ' + approvals.saved,
      '草稿  ' + (composer ? (composer.directive ? '^goal · ' : '') + composer.characters + ' 字符 · ' + composer.references + ' 项引用'
        : workspace ? '运行端需更新' : '未选择工作区'),
    ];
    const active = activity.activeModel;
    if (active && (active.providerId !== current.selection?.providerId || active.modelId !== current.selection?.modelId
      || effort(active) !== effort(current.selection))) {
      lines.push('运行中的模型  ' + active.providerId + ' / ' + active.modelId + ' · ' + effort(active));
    }
    return { data, text: lines.join('\n') };
  } finally { await client.close() }
}

async function start(input: Input, signal: AbortSignal) {
  const requested = value(input, 'port');
  const port = requested === undefined ? undefined : Number(requested);
  if (port !== undefined && (!Number.isSafeInteger(port) || port < 0 || port > 65535)) throw new Error('端口号无效');
  const service = await startService({
    host: value(input, 'host'), port, cert: value(input, 'cert'), key: value(input, 'tls-key'),
  }, signal);
  return emit({ data: service, text: '运行端已就绪 · 常驻\n访问地址  ' + service.url }, input.json);
}

async function runService(): Promise<number> {
  const controller = new AbortController();
  const stop = () => controller.abort(new Error('运行端退出'));
  process.on('SIGINT', stop);
  process.on('SIGTERM', stop);
  try { return await runRuntimeService(controller.signal) }
  finally { process.off('SIGINT', stop); process.off('SIGTERM', stop) }
}

async function main(argv: string[]): Promise<number> {
  const args = canonical(argv);
  const separator = args.indexOf('--');
  const options = separator < 0 ? args : args.slice(0, separator);
  if (!args.length || options.includes('--help') || options.includes('-h')) {
    const helpPath = options.slice(0, options.findIndex(arg => arg === '--help' || arg === '-h'));
    return emit({ data: null, text: help(helpPath) });
  }
  const selected = findCommand(args);
  if (!selected) {
    if (commands.some(command => matches(args, command.path))) return emit({ data: null, text: help(args) });
    throw new Error('未知命令 ' + args[0] + '。请运行 mokrew --help');
  }
  const input = parse(selected, args.slice(selected.path.length));
  const group = selected.path[0];
  if (group === 'version') return emit({ data: appVersion, text: appVersion }, input.json);
  if (group === 'terminal' && selected.path[1] === 'attach') {
    await (await import('./terminal-attach.js')).attachTerminal(input.positional[0]!);
    return 0;
  }
  if (group === 'tui') {
    if (input.json || !process.stdin.isTTY || !process.stdout.isTTY) throw new Error('请在交互式终端运行 mokrew tui');
    const path = installation().launcher('tui');
    const { runTui } = await import(pathToFileURL(path).href) as { runTui(): Promise<void> };
    await runTui();
    return 0;
  }

  const controller = new AbortController();
  const interrupt = () => controller.abort(new Error('操作已取消'));
  process.on('SIGINT', interrupt);
  process.on('SIGTERM', interrupt);
  try {
    if (group === 'start') return await start(input, controller.signal);
    if (group === 'stop') {
      const stopped = await stopService();
      return emit({ data: { state: 'stopped', stopped }, text: stopped ? '运行端已停止' : '本机运行端未启动' }, input.json);
    }
    const scope = createHash('sha256').update(terminalContext()).digest('hex');
    const legacyUrl = process.env.MOKREW_RUNTIME_URL;
    const directory = dataDirectory();
    if (group === 'login' || group === 'logout') {
      const local = await connectLocal(directory);
      if (!local) throw unavailable();
      try {
        const outcome = group === 'login' ? await signIn(local, !input.flags.has('no-browser'), controller.signal)
          : await signOut(local, controller.signal);
        if (input.json && outcome.notice) process.stderr.write(safeTerminal(outcome.notice) + '\n');
        return emit(outcome, input.json);
      } finally { await local.close() }
    }
    if (group === 'connect' || group === 'disconnect') {
      const control = await connectLocal(directory, 'cli', { scope });
      if (!control) throw unavailable();
      try {
        if (group === 'connect') return emit(await connectSsh(control, input.positional[0], input.json, controller.signal), input.json);
        await control.call('runtime.ssh.disconnect', {}, controller.signal);
        return emit({ data: { connection: 'local', online: true }, text: '已切回本机' }, input.json);
      } finally { await control.close() }
    }
    const base = await connect(directory, 'cli', { scope });
    if (!base) throw unavailable();
    const target = legacyUrl ? undefined : (await base.call<RuntimeConnection>('runtime.ssh.status', {}, controller.signal)
      .catch(error => {
        if (errorText(error) === '运行端不支持 SSH 连接管理') return undefined;
        throw error;
      }))?.target;
    const account = target && group === 'status'
      ? await base.call<AccountStatus>('account.status', {}, controller.signal) : undefined;
    if (target && !target.online) {
      if (group !== 'status') throw new Error('远程 · ' + target.host + ' · 已断线，可重连或运行 mokrew disconnect');
      return emit({ data: { runtime: { connection: 'remote', host: target.host, online: false },
        account: account ? { state: account.state, profile: account.profile } : null },
        text: '运行端  远程 · ' + target.host + ' · 已断线' + (target.error ? '\n' + target.error : '') +
          '\n墨伴账号  ' + accountLabel(account) }, input.json);
    }
    const profile = new Profile(target ? 'ssh:' + target.host : legacyUrl ? new URL(legacyUrl).origin : undefined);
    const client = target ? await connectLocal(directory, 'cli', { scope, route: target.route }) : base;
    if (!client) throw unavailable();
    if (group === 'status') {
      installation();
      const local = target ? await base.call<RuntimeIdentity>('runtime.status', {}, controller.signal) : undefined;
      return emit(await status(client, profile, controller.signal, target, local, account), input.json);
    }
    try {
      const context = await Context.open(client, profile, controller.signal, Boolean(target || legacyUrl));
      return emit(await selected.run!(context, input), input.json);
    } finally { await client.close() }
  } finally {
    process.removeListener('SIGINT', interrupt);
    process.removeListener('SIGTERM', interrupt);
  }
}

const argv = process.argv.slice(2);
try {
  if (argv[0] === '--runtime-service') process.exitCode = await runService();
  else if (argv[0] === '--ssh-runtime') await runSshRuntime();
  else if (argv[0] === '--ssh-askpass') {
    process.exitCode = await sshAskpass(argv[1] ?? process.env.MOKREW_SSH_ASKPASS_TEXT ?? '');
  }
  else if (argv[0] === '--chrome-native') process.exitCode = await (await import('./chrome-native.js')).chromeNative(argv.slice(1));
  else process.exitCode = await main(argv);
} catch (error) {
  const message = errorText(error);
  const endOfOptions = argv.indexOf('--');
  if ((endOfOptions < 0 ? argv : argv.slice(0, endOfOptions)).includes('--json')) {
    emit({ data: { state: 'failed', error: message } }, true);
  }
  process.stderr.write(safeTerminal(message) + '\n');
  process.exitCode = 1;
}
