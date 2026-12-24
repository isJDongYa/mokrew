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
import type { PromptTemplateVariable } from '@mokrew/contracts/schema';

const variables = {
  'workspace.id': { type: 'string | null', description: ['会话绑定的工作区 ID', 'ID of the workspace bound to the session'], example: 'workspace-id' },
  'workspace.name': { type: 'string | null', description: ['工作区名称', 'Workspace name'], example: 'test1' },
  'workspace.path': { type: 'string | null', description: ['工作区的本地绝对路径，虚拟工作区为空', 'Absolute workspace path, empty for a virtual workspace'], example: '/work/test1' },
  'workspace.defaultCwd': { type: 'string | null', description: ['会话的默认本地工作目录，虚拟工作区为空', 'Default local working directory, empty for a virtual workspace'], example: '/work/test1' },
  'workspace.virtual': { type: 'boolean', description: ['工作区是否为虚拟工作区', 'Whether the workspace is virtual'], example: 'false' },
  'session.id': { type: 'string', description: ['当前会话 ID', 'Current session ID'], example: 'session-id' },
  'session.language': { type: 'string', description: ['会话语言', 'Session language'], example: 'zh-CN' },
  'session.instructions': { type: 'string | null', description: ['创建会话或子任务时明确给出的专用指令', 'Explicit instructions supplied when creating a session or subtask'], example: 'Review the draft.' },
  'app.version': { type: 'string', description: ['墨伴应用版本', 'Mokrew application version'], example: '0.1.0' },
  'runtime.platform': { type: 'string', description: ['运行端操作系统标识', 'Runtime operating system identifier'], example: 'darwin' },
  'runtime.arch': { type: 'string', description: ['运行端 CPU 架构', 'Runtime CPU architecture'], example: 'arm64' },
  'runtime.kernelRelease': { type: 'string', description: ['运行端操作系统内核版本', 'Runtime operating system kernel release'], example: '25.1.0' },
  'runtime.locale': { type: 'string', description: ['运行端的区域语言标签', 'Runtime locale as a language tag'], example: 'zh-CN' },
  'runtime.timeZone': { type: 'string | null', description: ['运行端的默认时区', 'Runtime default time zone'], example: 'Asia/Shanghai' },
} as const;

type Variable = keyof typeof variables;
export type PromptValues = Record<Variable, string | boolean | null>;

export function promptVariables(language?: string): PromptTemplateVariable[] {
  const locale = language && !/^zh(?:-|$)/iu.test(language) ? 1 : 0;
  return Object.entries(variables).map(([name, variable]) => ({
    name, type: variable.type, description: variable.description[locale], example: variable.example,
  }));
}

type Branch = { kind: 'if'; name: Variable; yes: Node[]; no?: Node[] };
type Node = { kind: 'text'; value: string } | { kind: 'variable'; name: Variable } | Branch;

function templateError(source: string, offset: number, message: string): Error {
  const line = source.slice(0, offset).split('\n').length;
  return new Error('第 ' + line + ' 行 ' + message);
}

function isVariable(name: string): name is Variable {
  return Object.hasOwn(variables, name);
}

function variableName(name: string, source: string, offset: number): Variable {
  if (!isVariable(name)) throw templateError(source, offset, '未知模板变量 ' + name);
  return name;
}

function render(nodes: readonly Node[], values: PromptValues): string {
  return nodes.map(node => {
    if (node.kind === 'text') return node.value;
    const value = values[node.name];
    if (node.kind === 'variable') return String(value ?? '');
    return render(value ? node.yes : node.no ?? [], values);
  }).join('');
}

export function compilePrompt(source: string): (values: PromptValues) => string {
  const root: Node[] = [];
  const branches: { node: Branch; parent: Node[]; offset: number }[] = [];
  let current = root;
  let cursor = 0;
  while (cursor < source.length) {
    const start = source.indexOf('{{', cursor);
    if (start < 0) {
      current.push({ kind: 'text', value: source.slice(cursor) });
      break;
    }
    if (start > cursor && source[start - 1] === '\\') {
      current.push({ kind: 'text', value: source.slice(cursor, start - 1) + '{{' });
      cursor = start + 2;
      continue;
    }
    if (start > cursor) current.push({ kind: 'text', value: source.slice(cursor, start) });
    const end = source.indexOf('}}', start + 2);
    if (end < 0) throw templateError(source, start, '模板标记缺少 }}');
    const expression = source.slice(start + 2, end).trim();
    const condition = /^#if\s+(.*)$/su.exec(expression);
    if (condition) {
      const node: Branch = { kind: 'if', name: variableName(itemAt(condition, 1).trim(), source, start), yes: [] };
      current.push(node);
      branches.push({ node, parent: current, offset: start });
      current = node.yes;
    } else if (expression === 'else') {
      const branch = branches.at(-1);
      if (!branch || branch.node.no) throw templateError(source, start, 'else 需要对应的 if 分支');
      current = branch.node.no = [];
    } else if (expression === '/if') {
      const branch = branches.pop();
      if (!branch) throw templateError(source, start, '/if 需要对应的 if 分支');
      current = branch.parent;
    } else {
      current.push({ kind: 'variable', name: variableName(expression, source, start) });
    }
    cursor = end + 2;
  }
  const open = branches.at(-1);
  if (open) throw templateError(source, open.offset, 'if 分支缺少 {{/if}}');
  return values => render(root, values);
}
