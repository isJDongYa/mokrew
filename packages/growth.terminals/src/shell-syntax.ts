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
import { isObject } from '@mokrew/contracts/field-values';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import { basename } from 'node:path';
import type { ParamExp, Word } from 'sh-syntax/sync';
import type { ShellArgument } from './read-commands.js';
import { ShellIssue } from './shell-diagnostic.js';

export const quote = (value: string): string => "'" + value.replaceAll("'", "'\\''") + "'";
export const shellPath = (path: string): string => process.platform === 'win32' ? path.replaceAll('\\', '/') : path;

type ShellParser = Pick<typeof import('sh-syntax/sync'),
  'parse' | 'walk' | 'LangVariant' | 'BinCmdOperator' | 'RedirOperator' | 'UnTestOperator' | 'BinTestOperator'>;
function isParser(value: unknown): value is ShellParser {
  if (!isObject(value) || typeof value.parse !== 'function' || typeof value.walk !== 'function') return false;
  return ['LangVariant','BinCmdOperator','RedirOperator','UnTestOperator','BinTestOperator'].every(key => {
    const table = value[key];
    return isObject(table) && Object.keys(table).length > 0 && Object.values(table).every(Number.isInteger);
  });
}

// Loading this module initializes the WebAssembly parser. Defer it until
// the first POSIX command, including on Windows hosts that never use one.
const require = createRequire(import.meta.url);
let parser: ShellParser | undefined;
export function parseShell(source: string, shell?: string) {
  if (!parser) {
    const loaded:unknown = require('sh-syntax/sync');
    if (!isParser(loaded)) throw new Error('Shell 语法解析器不可用');
    parser = loaded;
  }
  const name = basename(shell ?? 'bash').replace(/\.exe$/iu, '');
  const { LangBash, LangPOSIX, LangZsh } = parser.LangVariant;
  const variant = name === 'zsh' ? LangZsh : ['sh', 'dash', 'ash'].includes(name) ? LangPOSIX : LangBash;
  return { parser, source, tree: parser.parse(source, { variant }) };
}

export type ParsedShell = ReturnType<typeof parseShell>;

function parameterName(part: ParamExp): string {
  const name = part.param?.value;
  if (!name || part.flags || part.excl || part.length || part.width || part.isSet || part.split ||
      part.globSubst || part.rcExpand || part.nestedParam || part.index || part.subscripts.length || part.modifiers.length ||
      part.slice || part.repl || part.names || part.exp) {
    throw new ShellIssue('dynamic', '无法静态确定变量展开' + (name ? ' $' + name : ''), part.dollar.line);
  }
  return name;
}

function parameter(part: ParamExp, variables?: ReadonlyMap<string, string>): string {
  const name = parameterName(part);
  const value = variables?.get(name);
  if (value === undefined) throw new ShellIssue('dynamic', '无法静态确定变量 $' + name + ' 的值', part.dollar.line);
  return value;
}

export function quotedVariable(word: Word, name: string): boolean {
  const outer = word.parts[0];
  if (word.parts.length !== 1 || outer?.type !== 'DblQuoted' || outer.dollar || outer.parts.length !== 1) return false;
  const inner = outer.parts[0];
  return inner?.type === 'ParamExp' && parameterName(inner) === name;
}

function dynamic(type: string): never {
  const description = type === 'CmdSubst' ? '命令替换' : type === 'ProcSubst' ? '进程替换'
    : type === 'ArithmExp' ? '算术展开' : '动态展开';
  throw new ShellIssue('dynamic', description + '的结果无法静态核实，需要授权');
}

// Only emit unquoted text for complete, recognized pathname pattern tokens. A partial
// character class must never become a literal prefix followed by an active '*'.
const tokens = /\\[\s\S]|\[[!^]?\]?(?:[\p{L}\p{N}_.-]|\[:(?:alnum|alpha|blank|cntrl|digit|graph|lower|print|punct|space|upper|xdigit):\])+\]|[*?]|[^\\*?[]+|./gsu;

export function readWord(word: Word, variables?: ReadonlyMap<string, string>, dialect?: string): ShellArgument {
  let value = '';
  let script = '';
  let glob = false;
  let mayBeOption = false;
  let expanded = 0;
  function expand(part: ParamExp): string {
    const text = parameter(part, variables);
    expanded += text.length;
    if (expanded > 128_000) throw new ShellIssue('unsupported', '变量展开后参数过长，请拆分命令', part.dollar.line);
    return text;
  }
  function literal(text: string): void {
    value += text;
    script += quote(text);
  }
  const first = word.parts[0];
  if (dialect === 'zsh' && first?.type === 'Lit' && /^=.+/u.test(first.value)) {
    throw new ShellIssue('dynamic', 'Zsh 的等号路径展开需要授权');
  }
  // Braces can span quoted fragments. Ignore quoted and escaped punctuation only.
  const unquoted = word.parts.map(part => part.type === 'Lit' ? part.value.replace(/\\./gsu, '_') : '_').join('');
  for (const [group] of unquoted.matchAll(/\{[^{}]*\}/gu)) {
    if (group.includes(',') || group.includes('..')) throw new ShellIssue('dynamic', '花括号展开需要授权');
  }
  for (const part of word.parts) {
    if (part.type === 'SglQuoted' && !part.dollar) {
      literal(part.value);
      continue;
    }
    if (part.type === 'DblQuoted' && !part.dollar) {
      let quoted = '';
      for (const inner of part.parts) {
        if (inner.type === 'ParamExp') quoted += expand(inner);
        else if (inner.type === 'Lit') quoted += inner.value.replace(/\\([\\$"\x60\n])/gu, (_, char: string) => char === '\n' ? '' : char);
        else dynamic(inner.type);
      }
      literal(quoted);
      continue;
    }
    if (part.type === 'ParamExp') {
      const text = expand(part);
      if (!/^[\p{L}\p{N}_./:+-]+$/u.test(text)) throw new ShellIssue('dynamic', '请用双引号包裹可能分词的变量', part.dollar.line);
      literal(text);
      continue;
    }
    if (part.type !== 'Lit') dynamic(part.type);
    let raw = part.value;
    if (!script && raw.startsWith('~')) {
      if (raw !== '~' && !raw.startsWith('~/')) throw new ShellIssue('dynamic', '带用户名的主目录展开需要授权');
      literal(shellPath(homedir()));
      raw = raw.slice(1);
    }
    for (const [token] of raw.matchAll(tokens)) {
      if (token.startsWith('\\')) {
        const char = token.slice(1);
        if (!char) throw new ShellIssue('syntax', '转义缺少后续字符');
        if (char !== '\n') literal(char);
      } else if (token === '[') {
        if (word.parts.length !== 1 || raw !== '[') throw new ShellIssue('unsupported', '无法完整核实通配符中的字符集，请检查方括号或使用引号');
        literal(token);
      } else if (token === '*' || token === '?' || token.startsWith('[')) {
        if (!value) mayBeOption = true;
        value += token;
        script += token;
        glob = true;
      } else literal(token);
    }
  }
  if (value.includes('\0')) throw new ShellIssue('syntax', '参数包含空字符');
  const line = first?.type === 'Lit' ? first.valuePos.line : first?.type === 'ParamExp' ? first.dollar.line
    : first?.type === 'SglQuoted' || first?.type === 'DblQuoted' ? first.left.line : undefined;
  return { value, script: script || "''", glob, mayBeOption, ...(line !== undefined && { line }) };
}
