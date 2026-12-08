import { toHtml } from 'hast-util-to-html';
import { refractor } from 'refractor/all';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkParse from 'remark-parse';
import remarkRehype from 'remark-rehype';
import { unified } from 'unified';
import type { Root, RootContent } from 'mdast';
import { mathFenceLanguages, normalizeMarkdownMathContent } from './markdown-math.js';
import type { MarkdownSourceRange } from './markdown-math.js';

const markdown = unified()
  .use(remarkParse)
  .use(remarkGfm)
  .use(remarkMath)
  .use(remarkRehype, { allowDangerousHtml: true })
  .freeze();

function protectedRanges(tree: Root): MarkdownSourceRange[] {
  const ranges: MarkdownSourceRange[] = [];
  function collect(node: Root | RootContent): void {
    const start = node.position?.start.offset;
    const end = node.position?.end.offset;
    if (start !== undefined && end !== undefined && ['code', 'inlineCode', 'html', 'math', 'inlineMath'].includes(node.type)) {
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
    const expression = quoteDepth ? brackets[1]!.replace(new RegExp('^(?: {0,3}>[ \\t]?){' + quoteDepth + '}', 'gmu'), '') : brackets[1]!;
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
  return toHtml(markdown.runSync(parseMarkdown(source)));
}

interface TextNode {
  type: string;
  value?: string;
  alt?: string | null;
  checked?: boolean | null;
  ordered?: boolean | null;
  start?: number | null;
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
