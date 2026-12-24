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
import { itemAt } from '@mokrew/contracts/field-values';
import { commands } from './commands.js';

type Command = typeof commands[number];

// Only match abbreviations in registered command paths. Values, flags and draft text stay literal.
const shortNames = new Map([
  ['workspace', 'ws'], ['session', 'ss'], ['message', 'msg'], ['reference', 'ref'], ['skill', 'sk'],
  ['sysprompt', 'sp'], ['question', 'que'], ['approval', 'ap'], ['provider', 'prov'], ['archive', 'arc'],
  ['connect', 'conn'], ['disconnect', 'disc'],
  ['status', 'st'], ['version', 'ver'], ['list', 'ls'], ['remove', 'rm'],
  ['content', 'ct'], ['permission', 'perm'], ['model', 'mdl'], ['thinking', 'th'],
  ['answer', 'ans'], ['pending', 'pend'], ['input', 'in'],
]);

const shortName = (word: string) => shortNames.get(word) ?? word;
const matches = (word: string, arg?: string) => word === arg || shortName(word) === arg;

export function findCommand(args: string[]) {
  return commands.filter(({ path }) => path.every((word, i) => matches(word, args[i])))
    .reduce<Command | undefined>((longest, command) => !longest || longest.path.length < command.path.length ? command : longest, undefined);
}

export function usage(command: Command) {
  const { path, usage } = command;
  const shortUsage = path[0] === 'session' && path[1] === 'permission' ? '[ro|ask|full]' : usage;
  const full = ['mokrew', ...path, usage].filter(Boolean).join(' ');
  const short = ['mk', ...path.map(shortName), shortUsage].filter(Boolean).join(' ');
  return full + '  或  ' + short;
}

const sections = [
  ['会话与消息', [
    ['workspace', '添加或切换工作区'],
    ['session', '切换会话、查看轮次、设置权限和模型'],
    ['sysprompt', '查看系统提示词或在会话首页切换'],
    ['message', '编辑、查看或发送草稿'],
    ['reference', '管理草稿中的文件、目录和技能引用'],
    ['goal', '标记目标草稿或管理已提交的目标'],
    ['question', '查看、回答或跳过 AI 提问'],
    ['approval', '处理授权请求或管理已保存的授权'],
    ['archive', '查看、还原或永久删除归档会话'],
  ]],
  ['模型与技能', [
    ['provider', '连接或切换模型提供商'],
    ['skill', '列出可用技能'],
    ['growth', '检查、安装和管理 Growth'],
  ]],
  ['运行端与账号', [
    ['start', '在后台启动本机运行端'],
    ['stop', '停止本机运行端'],
    ['status', '查看连接、会话、草稿、授权和模型状态'],
    ['connect', '连接 SSH 主机或查看已保存的主机'],
    ['disconnect', '断开 SSH 连接并切回本机'],
    ['login', '登录墨伴账号'],
    ['logout', '退出墨伴账号'],
    ['version', '显示版本'],
    ['license', '软件许可、源码、授权和席位'],
    ['tui', '打开交互式终端工作台'],
  ]],
] as const;

function overview() {
  const lines = ['用法  mokrew <命令> [参数]  或  mk <命令> [参数]', '全称和简写可以混用。运行 mk ss --help 查看会话命令。'];
  for (const [title, entries] of sections) {
    lines.push('', title);
    for (const [word, label] of entries) {
      lines.push('  ' + ('mokrew ' + word).padEnd(20) + ('mk ' + shortName(word)).padEnd(12) + label);
    }
  }
  lines.push('', '常用示例');
  for (const [path, label, value = '', shortValue = value] of [
    ['session content', '查看最后一轮'], ['session content', '查看第一轮', '1'], ['session content list', '列出全部轮次'],
    ['session permission', '切换到授权模式', 'approval', 'ask'],
    ['session model list', '列出可选模型'], ['sysprompt use', '为新会话选择系统提示词', '2'],
    ['question answer', '回答第二组问题', '2'],
  ] as const) {
    const full = ['mokrew', path, value].filter(Boolean).join(' ');
    const short = ['mk', ...path.split(' ').map(shortName), shortValue].filter(Boolean).join(' ');
    lines.push('  ' + full.padEnd(37) + short.padEnd(17) + label);
  }
  return lines.join('\n');
}

export function help(args: string[]) {
  if (!args.length) return overview();
  const entries = commands.filter(({ path }) => args.length <= path.length && args.every((arg, i) => matches(itemAt(path, i), arg)));
  if (!entries.length) {
    const group = commands.find(({ path }) => matches(itemAt(path, 0), args[0]))?.path[0];
    if (group) throw new Error('未知子命令。请运行 mk ' + shortName(group) + ' --help 查看用法');
    throw new Error('未知命令 ' + args[0] + '。请运行 mk --help 查看用法');
  }
  const exact = entries.findIndex(command => command.path.length === args.length);
  if (exact > 0) entries.unshift(...entries.splice(exact, 1));
  const lines = entries.flatMap(command => [
    usage(command),
    '  ' + command.description,
    ...command.options.map(option => '  --' + option.name + (option.value ? ' <' + option.value + '>' : '') + '  ' + option.description),
  ]);
  if (entries.some(command => ['message send', 'session use', 'session wait', 'session retry'].includes(command.path.join(' ')))) {
    lines.push('', '按 Esc 或 Ctrl+C 退出等待，任务会继续运行。用 mk ss wait 恢复等待。',
      '切回会话会显示待处理的授权。脚本可用 mk ap pend --json 查看请求。');
  }
  if (args.length === 1 && matches('message', args[0])) lines.push('', '正文与子命令同名时，加 -- 分隔，例如 mk msg -- send。');
  if (args.length === 1 && matches('reference', args[0])) lines.push('', '文件名与子命令同名时，加 -- 分隔，例如 mk ref -- ls。');
  if (entries.some(command => command.path[0] !== 'tui')) lines.push('', '通用选项  --json  输出结构化结果');
  return lines.join('\n');
}
