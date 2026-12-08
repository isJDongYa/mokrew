import type { NativeCall, NativeShellSyntax } from './native-shell-syntax.js';

function commandName(value: string): string {
  return value.replace(/^@/u, '').toLowerCase();
}

function commandOffset(words: string[]): number {
  let cursor = 0;
  while (cursor < words.length) {
    const name = commandName(words[cursor]!);
    if (name === 'else') { cursor += 1; continue }
    if (name === 'for') {
      const delimiter = words.findIndex((word, index) => index > cursor && /^do$/iu.test(word));
      if (delimiter < 0) return cursor;
      cursor = delimiter + 1;
      continue;
    }
    if (name !== 'if') break;
    let operand = cursor + 1;
    if (/^\/i$/iu.test(words[operand] ?? '')) operand += 1;
    if (/^not$/iu.test(words[operand] ?? '')) operand += 1;
    if (/^(exist|defined|errorlevel|cmdextversion)$/iu.test(words[operand] ?? '')) cursor = operand + 2;
    else if ((words[operand] ?? '').includes('==')) cursor = operand + 1;
    else if (/^(equ|neq|lss|leq|gtr|geq|==)$/iu.test(words[operand + 1] ?? '')) cursor = operand + 3;
    else break;
  }
  return cursor;
}

function commandWords(words: string[]): string[] {
  const [head, ...args] = words.slice(commandOffset(words));
  if (!head) return [];
  const program = head.replace(/^@/u, '');
  // Some CMD built-ins accept switches adjacent to the command or to one another.
  const attached = /^(rd|rmdir|del|erase|format)(\/.+)$/iu.exec(program);
  const name = attached?.[1] ?? program;
  const operands = attached ? [attached[2]!, ...args] : args;
  return [name, ...(/^(rd|rmdir|del|erase)$/iu.test(name)
    ? operands.flatMap(arg => /^\/(?:[fsq]\/)*[fsq]$/iu.test(arg) ? arg.match(/\/[fsq]/giu)! : [arg])
    : operands)];
}

export function parseCmd(source: string): NativeShellSyntax {
  const calls: NativeCall[] = [];
  const writes: NativeShellSyntax['writes'] = [];
  let uncertainty: string | undefined;
  let checkedStructure = true;
  let compound = false;
  let line = 1;
  let quoted = false;
  let groupDepth = 0;
  let tokenStart = -1;
  let word = '';
  let words: string[] = [];
  let callStart = -1;
  let headEnd = 0;
  let callLine = 1;
  let redirect: '<' | '>' | undefined;

  function finishWord(end: number): void {
    if (tokenStart < 0) return;
    if (redirect) {
      if (redirect === '>') writes.push({ path: word, line });
      redirect = undefined;
    } else {
      if (!words.length) { callStart = tokenStart; headEnd = end; callLine = line; }
      words.push(word);
    }
    tokenStart = -1;
    word = '';
  }

  function finishCall(end: number): void {
    finishWord(end);
    if (redirect) { uncertainty ??= 'CMD 重定向缺少目标'; redirect = undefined; }
    if (!words.length) return;
    const first = commandName(words[0]!);
    if (['if', 'for', 'else'].includes(first) || words[0]!.startsWith('@')) checkedStructure = false;
    if (first !== 'rem' && !first.startsWith('::')) calls.push({
      words: commandWords(words),
      start: callStart, headEnd, end, line: callLine,
    });
    else checkedStructure = false;
    words = [];
  }

  for (let index = 0; index < source.length; index += 1) {
    const char = source[index]!;
    if (char === '%') uncertainty ??= 'CMD 命令含有变量展开';
    if (char === '"') {
      if (tokenStart < 0) tokenStart = index;
      quoted = !quoted;
    } else if (!quoted && char === '^') {
      checkedStructure = false;
      if (tokenStart < 0) tokenStart = index;
      const escaped = source[++index];
      if (escaped === '\r' && source[index + 1] === '\n') index += 1;
      if (escaped === '\r' || escaped === '\n') line += 1;
      else if (escaped === undefined) uncertainty ??= 'CMD 转义缺少后续字符';
      else word += escaped;
    } else if (!quoted && (char === '>' || char === '<')) {
      finishWord(index);
      checkedStructure = false;
      compound = true;
      redirect = char;
      if (source[index + 1] === char) index += 1;
      if (source[index + 1] === '&' && /^[012]$/u.test(source[index + 2] ?? '')) {
        index += 2;
        redirect = undefined;
      }
    } else if (!quoted && (/[\n\r&|]/u.test(char) ||
      char === '(' && (!words.length && tokenStart < 0 || /^(?:if|for|else)$/iu.test(commandName(words[0] ?? ''))) ||
      char === ')' && groupDepth > 0)) {
      finishCall(index);
      if (char === '(' || char === ')') {
        groupDepth += char === '(' ? 1 : -1;
        checkedStructure = false;
      }
      if (char === '\n') line += 1;
      if (char !== '\r' && char !== '\n') compound = true;
    } else if (!quoted && (/[ \t]/u.test(char) || !words.length && /[;,=\v\f\xff]/u.test(char) ||
      /^(?:rd|rmdir|del|erase)$/iu.test(commandName(words[0] ?? '')) && /[;,\v\f\xff]/u.test(char))) {
      finishWord(index);
    } else {
      if (tokenStart < 0) tokenStart = index;
      if (char === '\r' || char === '\n') uncertainty ??= 'CMD 引号内含换行';
      word += char;
    }
  }
  finishCall(source.length);
  if (quoted) uncertainty ??= 'CMD 引号未闭合';
  if (groupDepth) uncertainty ??= 'CMD 命令块未闭合';
  return { calls, writes, checkedStructure: checkedStructure && !uncertainty, singleCommand: !compound && calls.length === 1, uncertainty };
}
