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
import { DEFAULT_STYLE, type Style } from './style.js';
import { line, span, wrapLine, type Line, type Span } from './text.js';
import { measureTextWidth } from './width.js';

export interface MarkdownRenderOptions {
  width?: number;
  baseStyle?: Style;
  codeStyle?: Style;
  accentStyle?: Style;
  keepWide?: boolean;
  blockLabel?(language: string): string;
}

type MarkdownLine = Line & { wide?: boolean };

export function renderMarkdown(source: string, options: MarkdownRenderOptions = {}): { lines: MarkdownLine[] } {
  const width = Math.max(0, Math.floor(options.width ?? 0));
  const lines = parseMarkdownLines(source, options);
  if (width <= 0) return { lines };
  return { lines: lines.flatMap(entry => options.keepWide && entry.wide ? [entry] : wrapLine(entry, width)) };
}

function parseMarkdownLines(source: string, options: MarkdownRenderOptions): MarkdownLine[] {
  const baseStyle = options.baseStyle ?? DEFAULT_STYLE;
  const codeStyle = options.codeStyle ?? { fg: 'cyan' };
  const accentStyle = options.accentStyle ?? { bold: true };
  const output: MarkdownLine[] = [];
  const rawLines = source.replace(/\r\n/g, '\n').split('\n');

  for (let index = 0; index < rawLines.length; index += 1) {
    const rawLine = rawLines[index] ?? '';
    const trimmed = rawLine.trim();

    const fenceMatch = rawLine.match(/^\s*(`{3,}|~{3,})([^\n]*)$/);
    if (fenceMatch) {
      const marker = itemAt(fenceMatch, 1)[0];
      const length = itemAt(fenceMatch, 1).length;
      const language = resolveDisplayLanguage(itemAt(fenceMatch, 2).trim().split(/\s+/)[0]);
      const blockLines: string[] = [];
      index += 1;
      while (index < rawLines.length) {
        const candidate = rawLines[index] ?? '';
        if (new RegExp(`^\\s*${marker}{${length},}\\s*$`).test(candidate)) {
          break;
        }
        blockLines.push(candidate);
        index += 1;
      }
      output.push(line(options.blockLabel?.(language) ?? (language === 'mermaid' ? 'Mermaid diagram' : `Code: ${language}`), accentStyle));
      output.push(...blockLines.map(entry => ({ ...line(entry, codeStyle), wide: true })));
      continue;
    }

    if (trimmed === '$$') {
      const blockLines: string[] = [];
      index += 1;
      while (index < rawLines.length) {
        const candidate = rawLines[index] ?? '';
        if (candidate.trim() === '$$') {
          break;
        }
        blockLines.push(candidate);
        index += 1;
      }
      output.push(line(options.blockLabel?.('TeX') ?? 'Formula', accentStyle));
      output.push(...blockLines.map(entry => ({ ...line(entry, codeStyle), wide: true })));
      continue;
    }

    const table = parseTableAt(rawLines, index, baseStyle, codeStyle, accentStyle);
    if (table) {
      output.push(...table.lines.map(entry => ({ ...entry, wide: true })));
      index = table.endIndex;
      continue;
    }

    const heading = /^(#{1,6})\s+(.*)$/.exec(rawLine);
    if (heading) {
      output.push(line(parseInlineMarkdown(itemAt(heading, 2), accentStyle, codeStyle, accentStyle)));
      continue;
    }

    const bullet = /^\s*[-*+]\s+(.*)$/.exec(rawLine);
    if (bullet) {
      output.push(line([
        span('• ', baseStyle),
        ...parseInlineMarkdown(itemAt(bullet, 1), baseStyle, codeStyle, accentStyle),
      ]));
      continue;
    }

    const ordered = /^(\s*)(\d+)[.)]\s+(.*)$/.exec(rawLine);
    if (ordered) {
      output.push(line([
        span(`${ordered[2]}. `, baseStyle),
        ...parseInlineMarkdown(itemAt(ordered, 3), baseStyle, codeStyle, accentStyle),
      ]));
      continue;
    }

    const quote = /^\s*>\s?(.*)$/.exec(rawLine);
    if (quote) {
      const quoteStyle = { ...baseStyle, dim: true };
      output.push(line(parseInlineMarkdown(itemAt(quote, 1), quoteStyle, codeStyle, { ...accentStyle, dim: true })));
      continue;
    }

    output.push(line(parseInlineMarkdown(rawLine, baseStyle, codeStyle, accentStyle)));
  }

  return output;
}

function resolveDisplayLanguage(language?: string): string {
  const normalized = (language ?? 'text').toLowerCase();
  if (!normalized || normalized === 'plaintext' || normalized === 'plain') {
    return 'text';
  }
  return normalized;
}

function parseTableAt(
  rawLines: string[],
  startIndex: number,
  baseStyle: Style,
  codeStyle: Style,
  accentStyle: Style,
): { lines: Line[]; endIndex: number } | null {
  const header = rawLines[startIndex] ?? '';
  const separator = rawLines[startIndex + 1] ?? '';
  if (!isMarkdownTableRow(header) || !isMarkdownTableSeparator(separator)) {
    return null;
  }

  const rows: string[][] = [parseTableCells(header)];
  let endIndex = startIndex + 1;
  for (let index = startIndex + 2; index < rawLines.length; index += 1) {
    const candidate = rawLines[index] ?? '';
    if (!isMarkdownTableRow(candidate)) {
      break;
    }
    rows.push(parseTableCells(candidate));
    endIndex = index;
  }

  const columnCount = Math.max(...rows.map((row) => row.length));
  const widths = Array.from({ length: columnCount }, (_, column) => (
    Math.max(...rows.map((row) => measurePlainTextWidth(row[column] ?? '')))
  ));

  return {
    lines: rows.map((row, rowIndex) => line(row.flatMap((cell, column) => {
      const text = column < columnCount - 1 ? padText(cell, widths[column] ?? 0) : cell;
      const style = rowIndex === 0 ? accentStyle : baseStyle;
      return [
        ...parseInlineMarkdown(text, style, codeStyle, accentStyle),
        ...(column < columnCount - 1 ? [span('  ', baseStyle)] : []),
      ];
    }))),
    endIndex,
  };
}

function isMarkdownTableRow(lineText: string): boolean {
  return lineText.trim().startsWith('|') && lineText.includes('|');
}

function isMarkdownTableSeparator(lineText: string): boolean {
  const cells = parseTableCells(lineText);
  return cells.length > 0 && cells.every((cell) => /^:?-{3,}:?$/.test(cell.trim()));
}

function parseTableCells(lineText: string): string[] {
  const trimmed = lineText.trim().replace(/^\|/, '').replace(/\|$/, '');
  return splitEscapedPipes(trimmed).map((cell) => cell.replace(/\\\|/g, '|').trim());
}

function splitEscapedPipes(value: string): string[] {
  const cells: string[] = [];
  let current = '';
  for (let index = 0; index < value.length; index += 1) {
    const char = value[index];
    if (char === '|' && value[index - 1] !== '\\') {
      cells.push(current);
      current = '';
      continue;
    }
    current += char;
  }
  cells.push(current);
  return cells;
}

function measurePlainTextWidth(value: string): number {
  return measureTextWidth(parseInlineMarkdown(value, DEFAULT_STYLE, DEFAULT_STYLE, DEFAULT_STYLE)
    .map((entry) => entry.text)
    .join(''));
}

function padText(value: string, width: number): string {
  const plainWidth = measurePlainTextWidth(value);
  return `${value}${' '.repeat(Math.max(0, width - plainWidth))}`;
}

function parseInlineMarkdown(source: string, baseStyle: Style, codeStyle: Style, accentStyle: Style): Span[] {
  if (!source) {
    return [span('', baseStyle)];
  }
  const spans: Span[] = [];
  let index = 0;

  while (index < source.length) {
    const rest = source.slice(index);
    const image = /^!\[([^\]]*)\]\(([^)]+)\)/.exec(rest);
    if (image) {
      spans.push(span(itemAt(image, 1), accentStyle));
      index += image[0].length;
      continue;
    }

    const link = /^\[([^\]]+)\]\(([^)]+)\)/.exec(rest);
    if (link) {
      spans.push(span(itemAt(link, 1), { ...accentStyle, underline: true }));
      index += link[0].length;
      continue;
    }

    const code = /^`([^`]+)`/.exec(rest);
    if (code) {
      spans.push(span(itemAt(code, 1), codeStyle));
      index += code[0].length;
      continue;
    }

    const boldAsterisk = /^\*\*([^*]+)\*\*/.exec(rest);
    if (boldAsterisk) {
      spans.push(span(itemAt(boldAsterisk, 1), accentStyle));
      index += boldAsterisk[0].length;
      continue;
    }

    const boldUnderscore = /^__([^_]+)__/.exec(rest);
    if (boldUnderscore) {
      spans.push(span(itemAt(boldUnderscore, 1), accentStyle));
      index += boldUnderscore[0].length;
      continue;
    }

    const strike = /^~~([^~]+)~~/.exec(rest);
    if (strike) {
      spans.push(span(itemAt(strike, 1), { ...baseStyle, dim: true }));
      index += strike[0].length;
      continue;
    }

    const italicAsterisk = /^\*([^*]+)\*/.exec(rest);
    if (italicAsterisk) {
      spans.push(span(itemAt(italicAsterisk, 1), { ...baseStyle, italic: true }));
      index += italicAsterisk[0].length;
      continue;
    }

    const italicUnderscore = /^_([^_]+)_/.exec(rest);
    if (italicUnderscore) {
      spans.push(span(itemAt(italicUnderscore, 1), { ...baseStyle, italic: true }));
      index += italicUnderscore[0].length;
      continue;
    }

    const nextMarker = findNextInlineMarker(source, index + 1);
    const end = nextMarker === -1 ? source.length : nextMarker;
    spans.push(span(source.slice(index, end), baseStyle));
    index = end;
  }

  return spans;
}

function findNextInlineMarker(source: string, start: number): number {
  const markers = ['![', '[', '`', '**', '__', '~~', '*', '_'];
  const indexes = markers
    .map((marker) => source.indexOf(marker, start))
    .filter((entry) => entry >= 0);
  return indexes.length > 0 ? Math.min(...indexes) : -1;
}
