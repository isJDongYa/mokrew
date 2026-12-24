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
import type { Redirect, TestExpr, WhileClause, Word } from 'sh-syntax/sync';
import type { ShellArgument } from './read-commands.js';
import { ShellIssue } from './shell-diagnostic.js';
import { quote, readWord, type ParsedShell } from './shell-syntax.js';

// These positions accept one quoted string. Keep loop data out of expression,
// option-value and format positions that can interpret the string a second time.
export function checkLoopData(program: string, args: ShellArgument[], item: ShellArgument): void {
  if (!args.includes(item)) return;
  if (program === 'printf') {
    const format = args[args[0]?.value === '--' ? 1 : 0];
    if (!format || format.glob || format.value.replace(/%%|%[-\d.]*s/gu, '').includes('%')) {
      throw new ShellIssue('dynamic', '请使用固定的 %s 格式输出循环变量');
    }
  } else if (program === 'test' || program === '[') {
    const parts = program === '[' && args.at(-1)?.value === ']' ? args.slice(0, -1) : args;
    if (parts.length === 1 ||
        parts.length === 2 && /^-[defhLnprSwxsz]$/u.test(itemAt(parts, 0).value) ||
        parts.length === 3 && ['=', '!=', '=='].includes(itemAt(parts, 1).value)) return;
    throw new ShellIssue('dynamic', '循环变量仅支持文件或字符串条件判断');
  }
}

export function hereDocument(redir: Redirect, stripTabs: boolean, bodies: string[]): string {
  if (!redir.closePos.line) throw new ShellIssue('syntax', 'Here-document 缺少结束标记', redir.opPos.line);
  const delimiter = redir.word?.parts[0];
  if (redir.word?.parts.length !== 1 || !delimiter ||
      !(delimiter.type === 'Lit' && /^\w+$/u.test(delimiter.value) ||
        delimiter.type === 'SglQuoted' && !delimiter.dollar ||
        delimiter.type === 'DblQuoted' && !delimiter.dollar && delimiter.parts.every(part => part.type === 'Lit'))) {
    throw new ShellIssue('unsupported', 'Here-document 需要明确的结束标记', redir.opPos.line);
  }
  let body = '';
  for (const part of redir.hdoc?.parts ?? []) {
    if (part.type !== 'Lit' || delimiter.type === 'Lit' && /[\\$\x60]/u.test(part.value)) {
      throw new ShellIssue('dynamic', 'Here-document 包含动态展开或转义，请用引号包裹结束标记或授权执行', redir.opPos.line);
    }
    body += part.value;
  }
  if (stripTabs) body = body.replace(/^\t+/gmu, '');
  if (body && !body.endsWith('\n')) throw new ShellIssue('syntax', 'Here-document 缺少结束换行', redir.opPos.line);
  // Quote a fresh delimiter so literal input can never become part of the generated script.
  const lines = new Set(body.split('\n'));
  let marker = 'MOKREW_INPUT';
  while (lines.has(marker)) marker += '_';
  bodies.push(body + marker);
  return '<<' + quote(marker);
}

export function conditionTest(parser: ParsedShell['parser'], expr: TestExpr | null, read: (word: Word) => ShellArgument): string {
  const { UnTestOperator: u, BinTestOperator: b } = parser;
  const unary = new Map<number, string>([
    [u.TsNot, '!'], [u.TsExists, '-e'], [u.TsRegFile, '-f'], [u.TsDirect, '-d'], [u.TsRead, '-r'],
    [u.TsWrite, '-w'], [u.TsExec, '-x'], [u.TsSmbLink, '-L'], [u.TsNoEmpty, '-s'], [u.TsNmPipe, '-p'],
    [u.TsSocket, '-S'], [u.TsEmpStr, '-z'], [u.TsNempStr, '-n'],
  ]);
  const binary = new Map<number, string>([
    [b.AndTest, '&&'], [b.OrTest, '||'], [b.TsBefore, '<'], [b.TsAfter, '>'], [b.TsMatch, '=='],
    [b.TsMatchShort, '='], [b.TsNoMatch, '!='], [b.TsNewer, '-nt'], [b.TsOlder, '-ot'], [b.TsDevIno, '-ef'],
    [b.TsEql, '-eq'], [b.TsNeq, '-ne'], [b.TsLeq, '-le'], [b.TsLss, '-lt'], [b.TsGeq, '-ge'], [b.TsGtr, '-gt'],
  ]);
  function render(node: TestExpr | null, numeric = false): string {
    if (node?.type === 'Word') {
      const arg = read(node);
      // Arithmetic tests evaluate expressions a second time, even when quoted.
      if (numeric && (arg.glob || !/^-?\d+$/u.test(arg.value))) throw new ShellIssue('dynamic', '数值比较需要明确的整数');
      return arg.script;
    }
    if (node?.type === 'ParenTest') return '( ' + render(node.x) + ' )';
    if (node?.type === 'UnaryTest') {
      const op = unary.get(node.op);
      if (op) return op + ' ' + render(node.x);
    }
    if (node?.type === 'BinaryTest') {
      const op = binary.get(node.op);
      if (op) {
        const integers = /^-(?:eq|ne|le|lt|ge|gt)$/u.test(op);
        return render(node.x, integers) + ' ' + op + ' ' + render(node.y, integers);
      }
    }
    throw new Error('该 [[ ]] 条件表达式需要授权');
  }
  return '[[ ' + render(expr) + ' ]]';
}

export function readCondition(cmd: WhileClause) {
  const stmt = cmd.cond[0];
  const call = stmt?.cmd;
  if (cmd.until || cmd.cond.length !== 1 || !stmt || stmt.negated || stmt.background || stmt.coprocess || stmt.disown ||
      stmt.redirs.length || call?.type !== 'CallExpr' || call.args.length !== 3 || call.assigns.length > 1) {
    throw new ShellIssue('unsupported', '只读 while 循环需要使用 read -r 逐行读取输入');
  }
  const setting = call.assigns[0];
  const [program, flag, variable] = call.args.map(arg => readWord(arg));
  if (setting && (setting.name?.value !== 'IFS' || setting.value && readWord(setting.value).value !== '' ||
        setting.array || setting.index || setting.append) ||
      program?.value !== 'read' || flag?.value !== '-r' || !variable) {
    throw new ShellIssue('unsupported', '只读 while 循环需要使用 read -r 和单个变量');
  }
  return { name: variable.value, prefix: 'while ' + (setting ? 'IFS= ' : '') + 'read -r ' };
}
