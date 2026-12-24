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
export const mathFenceLanguages = new Set(['katex', 'latex', 'math', 'tex']);
const BARE_BLOCK_MATH_ENVIRONMENTS = new Set([
  'aligned',
  'align',
  'align*',
  'array',
  'bmatrix',
  'Bmatrix',
  'cases',
  'equation',
  'equation*',
  'gather',
  'gather*',
  'matrix',
  'multline',
  'multline*',
  'pmatrix',
  'split',
  'vmatrix',
  'Vmatrix',
]);

function transformLineOutsideCodeSpans(line: string, transform: (segment: string) => string): string {
  let result = '';
  let cursor = 0;

  while (cursor < line.length) {
    const tickIndex = line.indexOf('`', cursor);
    if (tickIndex === -1) {
      result += transform(line.slice(cursor));
      break;
    }

    result += transform(line.slice(cursor, tickIndex));

    let tickCount = 1;
    while (line[tickIndex + tickCount] === '`') {
      tickCount += 1;
    }

    const fence = '`'.repeat(tickCount);
    const closingIndex = line.indexOf(fence, tickIndex + tickCount);
    if (closingIndex === -1) {
      result += line.slice(tickIndex);
      break;
    }

    result += line.slice(tickIndex, closingIndex + tickCount);
    cursor = closingIndex + tickCount;
  }

  return result;
}

function isMarkdownStructuralLine(line: string): boolean {
  return /^#{1,6}\s/.test(line)
    || /^>\s?/.test(line)
    || /^[-*+]\s/.test(line)
    || /^\d+\.\s/.test(line)
    || /^\|/.test(line);
}

const mathScript = /\b[A-Za-z][_^](?:\d|\{|[A-Za-z]\b)|\^\{/u;

function looksLikeBareMathLine(trimmed: string, insideEnvironment: boolean): boolean {
  if (!trimmed
    || trimmed.includes('`')
    || trimmed.includes('$')
    || isMarkdownStructuralLine(trimmed)
    || /^[A-Za-z]+:/.test(trimmed)
    || /[\u4e00-\u9fff]/.test(trimmed)
    || /^(const|let|var|return|function|import|export|if|else|for|while)\b/.test(trimmed)
    || !/^[\\A-Za-z0-9\s{}[\]()^_.,+\-*/=|&<>%!]+$/.test(trimmed)) {
    return false;
  }

  const hasCommand = /\\[A-Za-z]+/.test(trimmed);
  const hasScript = mathScript.test(trimmed);
  const hasCells = insideEnvironment && /&|\\\\/u.test(trimmed);
  if (!insideEnvironment && !hasCommand && !hasScript && !/[={}]/u.test(trimmed)) {
    return false;
  }

  const plainWordCount = (trimmed.match(/\b[A-Za-z]{2,}\b/g) ?? []).length;
  return hasCommand || hasScript || hasCells || plainWordCount <= 1;
}

function looksLikeBareInlineMath(text: string): boolean {
  const trimmed = text.trim();

  if (!trimmed
    || trimmed.includes('`')
    || trimmed.includes('$')
    || /[\u4e00-\u9fff]/.test(trimmed)
    || !/^[\\A-Za-z0-9\s{}[\]()^_.,+\-*/=|&<>!]+$/.test(trimmed)) {
    return false;
  }

  const hasStrongMathSignal = /\\[A-Za-z]+/.test(trimmed)
    || mathScript.test(trimmed)
    || /^[A-Za-z]\s*=/.test(trimmed)
    || /^\w+\([^)]*\)\s*=/.test(trimmed)
    || /\s=\s/.test(trimmed);

  if (!hasStrongMathSignal) {
    return false;
  }

  const plainWordCount = (trimmed.match(/\b[A-Za-z]{2,}\b/g) ?? []).length;
  return /\\[A-Za-z]+/.test(trimmed) || mathScript.test(trimmed) || plainWordCount <= 2;
}

export function mathExpressionForRender(source: string): string {
  // Recover missing bars in pasted math, including expressions already parsed by remark.
  return source
    .replace(/^\\left(\\(?:frac|dfrac|tfrac|sqrt)\b[\s\S]*?)\s*\\right$/u, '\\left|$1 \\right|')
    .replace(/^\\left\\(\\[A-Za-z]+[\s\S]*?)\s*\\right\\$/u, '\\left\\|$1 \\right\\|')
    .replace(/^\\begin\{multline\*?\}([\s\S]*)\\end\{multline\*?\}$/u, '\\begin{gathered}$1\\end{gathered}');
}

function replaceInlineMathDelimiters(line: string): string {
  return transformLineOutsideCodeSpans(line, (segment) => segment.replace(/(?<!\\)\\\((.+?)(?<!\\)\\\)/gu,
    (_match, expression: string) => {
      const width = [...expression.matchAll(/\$+/gu)].reduce((length, next) => Math.max(length, next[0].length + 1), 1);
      const delimiter = '$'.repeat(width);
      return delimiter + expression + delimiter;
    }));
}

function escapeShellPromptLine(line: string): string {
  if (line.slice(line.indexOf('$') + 1).includes('$')) return line;
  return line.replace(/^(\s*)\$\s+([A-Za-z][\w.-]*(?:\s+.*)?)$/u, (_match, leadingWhitespace: string, commandText: string) => {
    return `${leadingWhitespace}\\$ ${commandText}`;
  });
}

function wrapBareInlineMathSegments(line: string): string {
  return transformLineOutsideCodeSpans(line, (segment) => {
    if (segment.includes('$')) {
      return segment;
    }

    return segment.replace(
      /([:：]\s*|[\u4e00-\u9fff]\s+)([^。；？（）]+?)(?=(?:\s+[\u4e00-\u9fff]|[。；？]|[（]|$))/gu,
      (match, prefix: string, candidate: string) => {
        if (!looksLikeBareInlineMath(candidate)) {
          return match;
        }

        return `${prefix}$${candidate.trim()}$`;
      },
    );
  });
}

function isExplicitMathParagraph(lines: string[]): boolean {
  const trimmedLines = lines.map((line) => line.trim()).filter(Boolean);
  return trimmedLines.some((line) => line === '$$');
}

function normalizeBareMathEnvironmentParagraph(lines: string[]): string[] {
  const firstMatch = lines[0]?.trim().match(/^\\begin\{([^}]+)\}$/);
  const lastMatch = lines.at(-1)?.trim().match(/^\\end\{([^}]+)\}$/);

  if (!firstMatch || !lastMatch || firstMatch[1] !== lastMatch[1]) {
    return lines;
  }

  const innerLines = lines.slice(1, -1);
  switch (firstMatch[1]) {
    case 'equation':
    case 'equation*':
    case 'multline':
    case 'multline*':
      return innerLines;
    case 'align':
    case 'align*':
      return ['\\begin{aligned}', ...innerLines, '\\end{aligned}'];
    case 'gather':
    case 'gather*':
      return ['\\begin{gathered}', ...innerLines, '\\end{gathered}'];
    default:
      return lines;
  }
}

function isBareMathParagraph(lines: string[]): boolean {
  const trimmedLines = lines.map((line) => line.trim()).filter(Boolean);
  const environments: string[] = [];
  return trimmedLines.length > 0 && trimmedLines.every(line => {
    if (!looksLikeBareMathLine(line, environments.length > 0)) return false;
    for (const [, boundary, name = ''] of line.matchAll(/(?<!\\)\\(begin|end)\{([^{}]+)\}/gu)) {
      if (!BARE_BLOCK_MATH_ENVIRONMENTS.has(name)) continue;
      if (boundary === 'begin') environments.push(name);
      else if (environments.pop() !== name) return false;
    }
    return true;
  }) && environments.length === 0;
}

function normalizeTextMathDelimiters(content: string): string {
  const normalizedBlocks = content.replace(
    /(^|\n) {0,3}\\\[\s*\n?([\s\S]*?)\n? {0,3}\\\][ \t]*(?=\n|$)/g,
    (_match, prefix: string, expression: string) => `${prefix}$$\n${expression.trim()}\n$$`,
  );

  const normalizedInlineBlocks = normalizedBlocks.replace(
    /(?<!\$)\$((?=[^$\n]*\\)[^$\n][\s\S]*?)\n\$(?!\$)/g,
    (_match, expression: string) => `$${expression.trim()}$`,
  );

  const lines = normalizedInlineBlocks.split('\n');
  const normalizedLines: string[] = [];
  let paragraph: string[] = [];

  const flushParagraph = () => {
    if (paragraph.length === 0) {
      return;
    }

    const normalizedParagraph = paragraph
      .map((line) => escapeShellPromptLine(line))
      .map((line) => replaceInlineMathDelimiters(line));

    if (isExplicitMathParagraph(normalizedParagraph)) {
      normalizedLines.push(...normalizedParagraph);
    } else if (isBareMathParagraph(normalizedParagraph)) {
      normalizedLines.push('$$', ...normalizeBareMathEnvironmentParagraph(normalizedParagraph), '$$');
    } else {
      normalizedLines.push(...normalizedParagraph.map((line) => wrapBareInlineMathSegments(line)));
    }

    paragraph = [];
  };

  for (const line of lines) {
    if (line.trim().length === 0) {
      flushParagraph();
      normalizedLines.push('');
      continue;
    }

    paragraph.push(line);
  }

  flushParagraph();
  return normalizedLines.join('\n');
}

export interface MarkdownSourceRange { start: number; end: number }

export function normalizeMarkdownMathContent(content: string, protectedRanges: MarkdownSourceRange[]): string {
  // Keep the original Markdown syntax of code, HTML and already recognized math.
  // A token for each protected line preserves the surrounding block and list structure.
  let marker = '\uE000';
  while (content.includes(marker)) marker += '\uE000';
  let masked = '';
  let cursor = 0;
  const protectedText: string[] = [];
  for (const range of protectedRanges) {
    masked += content.slice(cursor, range.start);
    masked += content.slice(range.start, range.end).replace(/[^\r\n]+/gu, text => {
      const index = protectedText.push(text) - 1;
      return marker + index + '\uE001';
    });
    cursor = range.end;
  }
  masked += content.slice(cursor);
  return normalizeTextMathDelimiters(masked).replace(new RegExp(marker + '(\\d+)\uE001', 'gu'),
    (_token, index: string) => itemAt(protectedText, Number(index)));
}
