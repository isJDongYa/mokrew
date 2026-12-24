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
export type MathSequence = readonly MathTerm[];
export type MathTerm =
  | { kind: 'text'; value: string }
  | { kind: 'fraction'; numerator: MathSequence; denominator: MathSequence }
  | { kind: 'root'; radicand: MathSequence; degree?: MathSequence }
  | { kind: 'script'; base: MathSequence; sub?: MathSequence; sup?: MathSequence; pre?: true }
  | { kind: 'fence'; open: string; close: string; body: MathSequence }
  | { kind: 'matrix'; rows: MathSequence[][] }
  | { kind: 'accent'; mark: string; body: MathSequence }
  | { kind: 'operator'; symbol: string; lower?: MathSequence; upper?: MathSequence; body: MathSequence };

const fences = new Map([['(', ')'], ['[', ']'], ['{', '}']]);
const operators = new Set([...('∫∬∭∮∯∰∑∏∐⋃⋂')]);
const markToWord = new Map([['̂', 'hat'], ['̃', 'tilde'], ['̇', 'dot'], ['̈', 'ddot'], ['⃗', 'vec'], ['¯', 'overbar'], ['_', 'underbar']]);
const words = new Map([...markToWord].map(([mark, word]) => [word, mark]));
const symbols: Readonly<Record<string, string>> = Object.freeze({
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', theta: 'θ', lambda: 'λ', mu: 'μ', pi: 'π', sigma: 'σ',
  phi: 'φ', omega: 'ω', Gamma: 'Γ', Delta: 'Δ', Sigma: 'Σ', Omega: 'Ω', infty: '∞', times: '×', cdot: '⋅',
  le: '≤', ge: '≥', ne: '≠', pm: '±', to: '→', int: '∫', iint: '∬', iiint: '∭', oint: '∮', sum: '∑', prod: '∏',
});
const maxLength = 8_192;
const maxDepth = 48;
const syntax = /[\\/^_()[\]{}&@□"]/u;
const atom = /^(?:[\p{L}\p{M}]|\p{N}+(?:[.,]\p{N}+)?)$/u;
const badText = /[\u0000-\u001f\u007f\uFFFE\uFFFF\uD800-\uDFFF]/u;

export function combineMathText(items: MathTerm[]): MathTerm[] {
  const result: MathTerm[] = [];
  for (const term of items) {
    const previous = result.at(-1);
    if (previous?.kind === 'text' && term.kind === 'text') previous.value += term.value;
    else if (term.kind !== 'text' || term.value) result.push(term.kind === 'text' ? { ...term } : term);
  }
  return result;
}

export function formatUnicodeMath(sequence: MathSequence): string {
  const group = (terms: MathSequence): string => terms.length === 0 ? '□' : terms.map(format).join('');
  const pack = (terms: MathSequence): string => {
    const text = group(terms);
    return atom.test(text) || text === '□' ? text : '(' + text + ')';
  };
  const scripts = (sub?: MathSequence, sup?: MathSequence): string =>
    (sub === undefined ? '' : '_' + pack(sub)) + (sup === undefined ? '' : '^' + pack(sup));
  const format = (term: MathTerm): string => {
    switch (term.kind) {
      case 'text': {
        // UnicodeMath uses quoted strings for literal operator text and significant spaces.
        return syntax.test(term.value) || term.value.includes(' ') || [...term.value].some(ch => operators.has(ch))
          || /[√■█]/u.test(term.value) ? '"' + term.value.replace(/["\\]/gu, '\\$&') + '"' : term.value;
      }
      case 'fraction':
        return pack(term.numerator) + '/' + pack(term.denominator);
      case 'root':
        return '√(' + (term.degree ? group(term.degree) + '&' : '') + group(term.radicand) + ')';
      case 'script': {
        const changes = scripts(term.sub, term.sup);
        return term.pre ? changes + ' ' + pack(term.base) : pack(term.base) + changes;
      }
      case 'fence':
        return term.open + group(term.body) + term.close;
      case 'matrix':
        return '\\matrix(' + term.rows.map(row => row.map(group).join('&')).join('@') + ')';
      case 'accent':
        return term.mark === '¯' || term.mark === '_' ? '\\' + markToWord.get(term.mark) + '(' + group(term.body) + ')'
          : pack(term.body) + term.mark;
      case 'operator':
        return term.symbol + scripts(term.lower, term.upper) + ' ' + pack(term.body);
    }
  };
  return group(sequence);
}

type Token = { value: string; literal?: true };

export function readUnicodeMath(source: string): MathSequence {
  if (source.length > maxLength || badText.test(source)) throw new TypeError('UnicodeMath input is too long or contains invalid characters');
  const tokens = tokenize(source);
  let cursor = 0;
  const peek = (): Token | undefined => tokens[cursor];
  const take = (): Token | undefined => tokens[cursor++];
  const at = (text: string): boolean => peek()?.value === text && !peek()?.literal;
  const consume = (text: string): boolean => at(text) && Boolean(take());
  const expectToken = (text: string): void => {
    if (!consume(text)) throw new Error('Expected ' + text + ' in the UnicodeMath expression');
  };
  const space = (): boolean => consume(' ');
  const bounded = (depth: number): void => {
    if (depth > maxDepth) throw new RangeError('UnicodeMath expression is nested too deeply');
  };
  function sequence(stops: readonly string[], depth: number): MathTerm[] {
    bounded(depth);
    const terms: MathTerm[] = [];
    while (peek() && !stops.some(at)) {
      if (space()) continue;
      const term = expression(depth + 1);
      if (term) terms.push(term);
    }
    return combineMathText(terms);
  }
  function enclosed(depth: number): MathSequence {
    expectToken('(');
    const nested = sequence([')'], depth + 1);
    expectToken(')');
    return nested;
  }
  function argument(depth: number, scripted = false): MathSequence {
    bounded(depth);
    while (space()) { /* UnicodeMath command terminators are not content. */ }
    if (at('(')) return enclosed(depth + 1);
    if (consume('□')) return [];
    const item = primary(depth + 1);
    if (!item) return [];
    return scripted && (at('_') || at('^')) ? [{ kind: 'script', base: [item], ...scriptArgs(depth + 1) }] : [item];
  }
  function scriptArgs(depth: number) {
    let sub: MathSequence | undefined;
    let sup: MathSequence | undefined;
    while (at('_') || at('^')) {
      const side = take()?.value;
      if (side === '_') {
        if (sub !== undefined) throw new Error('UnicodeMath subscript is repeated');
        sub = argument(depth + 1);
      } else {
        if (sup !== undefined) throw new Error('UnicodeMath superscript is repeated');
        sup = argument(depth + 1);
      }
    }
    return { ...(sub && { sub }), ...(sup && { sup }) };
  }
  function matrix(depth: number): MathTerm {
    while (space()) { /* Permit the Word AutoCorrect separator. */ }
    expectToken('(');
    const rows: MathSequence[][] = [];
    do {
      const row: MathSequence[] = [];
      do { row.push(sequence(['&', '@', ')'], depth + 1)) } while (consume('&'));
      rows.push(row);
    } while (consume('@'));
    expectToken(')');
    const columns = itemAt(rows, 0).length;
    if (rows.length > 40 || columns > 40 || rows.some(row => row.length !== columns))
      throw new Error('UnicodeMath matrices must have equal row lengths and fit within 40 rows and columns');
    return { kind: 'matrix', rows };
  }
  function root(depth: number): MathTerm {
    while (space()) { /* Permit the Word AutoCorrect separator. */ }
    if (!consume('(')) return { kind: 'root', radicand: argument(depth + 1) };
    const first = sequence(['&', ')'], depth + 1);
    const term: MathTerm = consume('&') ? { kind: 'root', radicand: sequence([')'], depth + 1), degree: first }
      : { kind: 'root', radicand: first };
    expectToken(')');
    return term;
  }
  function primary(depth: number): MathTerm | undefined {
    bounded(depth);
    const token = take();
    if (!token) throw new Error('UnicodeMath operand is missing');
    if (token.literal) return { kind: 'text', value: token.value };
    const value = token.value;
    const close = fences.get(value);
    if (close) {
      const body = sequence([close], depth + 1);
      expectToken(close);
      return { kind: 'fence', open: value, close, body };
    }
    if (value === '√' || value === '\\sqrt') return root(depth + 1);
    if (value === '■' || value === '\\matrix') return matrix(depth + 1);
    if (value === '\\overbar' || value === '\\underbar') {
      while (space()) { /* Permit a space after the keyword. */ }
      return { kind: 'accent', mark: value === '\\overbar' ? '¯' : '_', body: enclosed(depth + 1) };
    }
    if (operators.has(value)) {
      const { sub, sup } = scriptArgs(depth + 1);
      if (!space()) throw new Error('Separate a UnicodeMath large operator from its operand with a space');
      return { kind: 'operator', symbol: value, ...(sub && { lower: sub }), ...(sup && { upper: sup }), body: argument(depth + 1, true) };
    }
    if (value === '□') return undefined;
    if (syntax.test(value) || words.has(value.slice(1)) || markToWord.has(value) || value === '█')
      throw new Error('Unsupported or misplaced UnicodeMath token ' + value);
    return { kind: 'text', value };
  }
  function expression(depth: number): MathTerm | undefined {
    let term: MathTerm | undefined;
    if (at('_') || at('^')) {
      const args = scriptArgs(depth + 1);
      if (!space()) throw new Error('Separate a UnicodeMath left script from its base with a space');
      term = { kind: 'script', ...args, base: argument(depth + 1), pre: true };
    } else {
      term = primary(depth + 1);
      if (!term) return;
      const grouped = () => term?.kind === 'fence' && term.open === '(' ? term.body : term ? [term] : [];
      const mark = peek()?.value;
      const accent = mark && (markToWord.has(mark) && mark !== '_' && mark !== '¯' ? mark
        : mark.startsWith('\\') && !['\\overbar','\\underbar'].includes(mark) ? words.get(mark.slice(1)) : undefined);
      if (accent) {
        take();
        term = { kind: 'accent', mark: accent, body: grouped() };
      }
      if (at('_') || at('^')) term = { kind: 'script', base: grouped(), ...scriptArgs(depth + 1) };
    }
    if (consume('/')) {
      const numerator = term.kind === 'fence' && term.open === '(' ? term.body : [term];
      return { kind: 'fraction', numerator, denominator: argument(depth + 1, true) };
    }
    return term;
  }
  const decoded = sequence([], 0);
  if (!decoded.length && source.trim() !== '□' && source.trim()) throw new Error('UnicodeMath expression did not contain a usable term');
  return decoded;
}

function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  for (let index = 0; index < source.length;) {
    const code = source.codePointAt(index);
    if (code === undefined) break;
    const char = String.fromCodePoint(code);
    if (char === '"') {
      const end = /^"((?:[^"\\]|\\["\\])*)"/u.exec(source.slice(index));
      if (!end) throw new Error('UnicodeMath quoted text is not closed');
      tokens.push({ value: itemAt(end, 1).replace(/\\(["\\])/gu, '$1'), literal: true });
      index += end[0].length;
      continue;
    }
    if (char === '\\') {
      const command = /^\\([A-Za-z]+) */u.exec(source.slice(index));
      if (command) {
        const keyword = itemAt(command, 1);
        const supported = Object.hasOwn(symbols, keyword) ? symbols[keyword] : undefined;
        if (!supported && !['sqrt','matrix'].includes(keyword) && !words.has(keyword))
          throw new Error('Unsupported UnicodeMath keyword \\' + keyword);
        tokens.push({ value: supported || '\\' + keyword });
        if (supported && command[0].endsWith(' ')) tokens.push({ value: ' ' });
        index += command[0].length;
        continue;
      }
      const escaped = [...source.slice(index + 1)][0];
      if (!escaped || !syntax.test(escaped)) throw new Error('Unsupported UnicodeMath escape');
      tokens.push({ value: escaped, literal: true });
      index += 1 + escaped.length;
      continue;
    }
    const numeric = /^\p{N}+(?:[.,]\p{N}+)?/u.exec(source.slice(index));
    const value = numeric?.[0] ?? char;
    tokens.push({ value });
    index += value.length;
  }
  return tokens;
}
