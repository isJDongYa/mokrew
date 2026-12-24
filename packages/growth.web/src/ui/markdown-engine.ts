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
import { toHtml } from 'hast-util-to-html';
import type { Extension as FromMarkdownExtension } from 'mdast-util-from-markdown';
import { decodeString } from 'micromark-util-decode-string';
import type { Code, Extension, Tokenizer } from 'micromark-util-types';
import { refractor } from 'refractor/all';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkParse from 'remark-parse';
import remarkRehype from 'remark-rehype';
import { unified } from 'unified';
import type { Plugin } from 'unified';
import type { Literal, Root, RootContent } from 'mdast';
import { mathFenceLanguages, normalizeMarkdownMathContent } from './markdown-math.js';
import type { MarkdownSourceRange } from './markdown-math.js';

interface MarkdownScript extends Literal {
  type: 'markdownScript';
}

declare module 'mdast' {
  interface PhrasingContentMap {
    markdownScript: MarkdownScript;
  }
  interface RootContentMap {
    markdownScript: MarkdownScript;
  }
}

declare module 'micromark-util-types' {
  interface TokenTypeMap {
    markdownScript: 'markdownScript';
  }
}

const caret = '^'.charCodeAt(0);
const tilde = '~'.charCodeAt(0);
const backslash = '\\'.charCodeAt(0);
const space = ' '.charCodeAt(0);
const openingBrace = '{'.charCodeAt(0);
const closingBrace = '}'.charCodeAt(0);
const inlineDelimiters = new Set([..."`$<[]"].map(character => character.charCodeAt(0)));

const tokenizeScript: Tokenizer = function (effects, ok, nok) {
  const previous = this.previous;
  let marker: Code;
  let braceDepth: number | undefined;

  return function start(code) {
    if (code === previous) return nok(code);
    marker = code;
    effects.enter('markdownScript');
    effects.consume(code);
    return first;
  };

  function first(code: Code) {
    if (code === marker) return nok(code);
    // A caret within a TeX exponent cannot terminate a Markdown superscript.
    if (marker === caret && code === openingBrace) braceDepth = 0;
    return content(code);
  }

  function content(code: Code) {
    if (code === null || code <= space || inlineDelimiters.has(code)) return nok(code);
    effects.consume(code);
    if (braceDepth !== undefined) {
      if (code === openingBrace) braceDepth += 1;
      if (code === closingBrace && --braceDepth === 0) return closeBracedScript;
    } else if (code === marker) return end;
    return code === backslash ? escape : content;
  }

  function closeBracedScript(code: Code) {
    if (code !== marker) return nok(code);
    effects.consume(code);
    return end;
  }

  function escape(code: Code) {
    const escapedBrace = braceDepth !== undefined && (code === openingBrace || code === closingBrace);
    if (code !== marker && code !== backslash && code !== space && !escapedBrace) return content(code);
    effects.consume(code);
    return content;
  }

  function end(code: Code) {
    if (code === marker) return nok(code);
    effects.exit('markdownScript');
    return ok(code);
  }
};

const scriptConstruct = { tokenize: tokenizeScript };
const scriptSyntax: Extension = { text: { [caret]: scriptConstruct, [tilde]: scriptConstruct } };
const scriptAst: FromMarkdownExtension = {
  enter: {
    markdownScript(token) {
      const source = this.sliceSerialize(token);
      const value = decodeString(source.slice(1, -1).replace(/\\ /gu, ' '));
      this.enter({ type: 'markdownScript', value, data: { hName: source[0] === '^' ? 'sup' : 'sub' } }, token);
    },
  },
  exit: { markdownScript(token) { this.exit(token) } },
};

const remarkScript: Plugin = function () {
  const data = this.data();
  (data.micromarkExtensions ??= []).push(scriptSyntax);
  (data.fromMarkdownExtensions ??= []).push(scriptAst);
};

const markdown = unified()
  .use(remarkParse)
  .use(remarkGfm)
  .use(remarkScript)
  .use(remarkMath)
  .use(remarkRehype, { allowDangerousHtml: true })
  .freeze();

function protectedRanges(tree: Root): MarkdownSourceRange[] {
  const ranges: MarkdownSourceRange[] = [];
  function collect(node: Root | RootContent): void {
    const start = node.position?.start.offset;
    const end = node.position?.end.offset;
    if (start !== undefined && end !== undefined && ['code', 'inlineCode', 'html', 'math', 'inlineMath', 'markdownScript'].includes(node.type)) {
      ranges.push({ start, end });
    } else if ('children' in node) node.children.forEach(collect);
  }
  collect(tree);
  return ranges;
}

function displayMath(value: string): RootContent {
  return { type: 'math', value, data: { hName: 'pre', hChildren: [{ type: 'element', tagName: 'code',
    properties: { className: ['language-math', 'math-display'] }, children: [{ type: 'text', value }] }] } };
}

function prepareMath(node: RootContent, source: string): RootContent {
  if (node.type === 'code' && mathFenceLanguages.has(node.lang?.toLowerCase() ?? '')) return displayMath(node.value);
  if (node.type !== 'paragraph' && node.type !== 'inlineMath') {
    if ('children' in node) prepareMathChildren(node.children, source);
    return node;
  }
  const start = node.position?.start.offset ?? 0;
  const end = node.position?.end.offset ?? start;
  const original = source.slice(start, end);
  if (node.type === 'inlineMath') {
    const currency = /^\$\d[\d,.]*(?:\s|[,;])/u.test(original) && /\d/u.test(source[end] ?? '')
      && !/[\\_^=+*/<>]/u.test(node.value);
    return currency ? { type: 'text', value: original } : node;
  }
  if (node.children.length === 1 && node.children[0]?.type === 'inlineMath'
      && /^\${2,}[^\n]+\${2,}$/u.test(original)) return displayMath(node.children[0].value);
  const brackets = original.match(/^\\\[([\s\S]*?)\\\]$/u);
  if (brackets) {
    const prefix = source.slice(source.lastIndexOf('\n', start - 1) + 1, start);
    const quoteDepth = prefix.match(/>/gu)?.length ?? 0;
    const expression = quoteDepth ? itemAt(brackets, 1).replace(new RegExp('^(?: {0,3}>[ \\t]?){' + quoteDepth + '}', 'gmu'), '') : itemAt(brackets, 1);
    return displayMath(expression.trim());
  }
  prepareMathChildren(node.children, source);
  return node;
}

function prepareMathChildren(children: RootContent[], source: string): void {
  for (const [index, child] of children.entries()) children[index] = prepareMath(child, source);
}

function parseMarkdown(source: string): Root {
  const text = source.replace(/\r\n?/gu, '\n');
  const initial = markdown.parse(text);
  const normalized = normalizeMarkdownMathContent(text, protectedRanges(initial));
  const tree = text === normalized ? initial : markdown.parse(normalized);
  prepareMathChildren(tree.children, normalized);
  return tree;
}

export function markdownHtml(source: string): string {
  // renderMarkdown sanitizes the serialized markup before it reaches the workbench DOM.
  return toHtml(markdown.runSync(parseMarkdown(source)), { allowDangerousHtml: true });
}

interface TextNode {
  type: string;
  value?: string;
  alt?: string | null | undefined;
  checked?: boolean | null | undefined;
  ordered?: boolean | null | undefined;
  start?: number | null | undefined;
  children?: TextNode[];
}

function plainText(node: TextNode): string {
  const children = node.children ?? [];
  switch (node.type) {
    case 'image':
    case 'imageReference': return node.alt ?? '';
    case 'html': return (node.value ?? '').replace(/<!--[^]*?-->|<[^>]*>/gu, '');
    case 'break': return '\n';
    case 'root':
    case 'blockquote':
    case 'footnoteDefinition': return children.map(plainText).filter(Boolean).join('\n\n');
    case 'tableRow': return children.map(plainText).join('\t');
    case 'table': return children.map(plainText).join('\n');
    case 'list':
      return children.map((item, index) => {
        const marker = item.checked === true ? '[x] ' : item.checked === false ? '[ ] ' : '';
        return (node.ordered ? (index + (node.start ?? 1)) + '. ' : '• ') + marker + plainText(item);
      }).join('\n');
    case 'listItem': return children.map(plainText).join('\n');
    default: return node.value ?? children.map(plainText).join('');
  }
}

export function markdownPlainText(source: string): string {
  return plainText(parseMarkdown(source)).trim();
}

export function highlightMarkdownCode(source: string, language: string): string | undefined {
  const syntax = ['sh', 'shell', 'zsh'].includes(language) ? 'bash' : language;
  if (syntax === 'text' || !refractor.registered(syntax)) return undefined;
  return toHtml(refractor.highlight(source, syntax));
}
