import { toHtml } from 'hast-util-to-html';
import { refractor } from 'refractor/all';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkParse from 'remark-parse';
import remarkRehype from 'remark-rehype';
import { unified } from 'unified';

const markdown = unified()
  .use(remarkParse)
  .use(remarkGfm)
  .use(remarkMath)
  .use(remarkRehype, { allowDangerousHtml: true })
  .freeze();

export function markdownHtml(source: string): string {
  return toHtml(markdown.runSync(markdown.parse(source)));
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
  return plainText(markdown.parse(source)).trim();
}

export function highlightMarkdownCode(source: string, language: string): string | undefined {
  const syntax = ['sh', 'shell', 'zsh'].includes(language) ? 'bash' : language;
  if (syntax === 'text' || !refractor.registered(syntax)) return undefined;
  return toHtml(refractor.highlight(source, syntax));
}
