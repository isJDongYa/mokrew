import { docxObjectScopes, readDocxAgentObjects } from './agentObjects.js';
import type { DocxAgentDrawing, DocxAgentObjectWord } from './agentObjects.js';
import { readDocxPackageView, type DocxPackageView } from './packageView.js';

type Fields = Record<string, unknown>;

type Run = Fields & { text: string; image?: DocxAgentDrawing; revision?: { id?: string; type?: string } };
type Paragraph = {
  type: 'paragraph'; id: string; text: string; runs: readonly Run[];
  outlineLevel?: number; styleId?: string; paragraphFormat?: Fields;
};
type Cell = {
  id: string; gridColumnIndex: number; colSpan?: number; verticalMerge?: string; blocks: readonly Block[];
};
type Row = { id: string; gridBefore?: number; gridAfter?: number; cells: readonly Cell[] };
type Table = {
  type: 'table'; id: string; caption?: string; columnWidths: readonly number[]; rows: readonly Row[];
};
type Block = Paragraph | Table | { type: string; id?: string; text?: string };
type Story = { type: string; partPath: string; inherited?: boolean; textParagraphs?: readonly (readonly string[])[] };
type Section = {
  id: string; startBlockIndex: number; endBlockIndex: number; pageLayout: Fields;
  differentFirstPage?: boolean; headers?: readonly Story[]; footers?: readonly Story[];
};
export type DocxReadAst = DocxPackageView & {
  word: Omit<DocxAgentObjectWord, 'blocks'> & {
    blocks: readonly Block[]; sections: readonly Section[]; trackChanges?: boolean; revisions?: readonly unknown[];
  };
};
type Location = { sectionId?: string; tableId?: string; rowId?: string; cellId?: string };
type LocatedNode = { kind: 'paragraph'; node: Paragraph; location: Location }
  | { kind: 'table'; node: Table; location: Location }
  | { kind: 'cell'; node: Cell; location: Location };

const scopes = ['overview', 'outline', 'body', 'section', 'paragraph', 'table', 'cell', 'search', 'package', ...docxObjectScopes] as const;
const identifiers = new Set(['section', 'paragraph', 'table', 'cell']);
const paragraphProperties = ['alignment', 'leftIndent', 'rightIndent', 'startIndent', 'endIndent', 'firstLineIndent',
  'hangingIndent', 'spaceBefore', 'spaceAfter', 'lineSpacing', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore',
  'numberingId', 'numberingLevel'];
const textProperties = ['bold', 'italic', 'strike', 'underline', 'underlineStyle', 'fontFamily', 'fontSize',
  'color', 'highlight', 'styleId', 'href', 'fieldId', 'verticalAlign'];

function pickProperties(record: Fields | undefined, keys: readonly string[]): Fields {
  return Object.fromEntries(keys.flatMap(key => record?.[key] === undefined ? [] : [[key, record[key]]]));
}

function isParagraph(block: Block): block is Paragraph {
  return block.type === 'paragraph';
}

function isTable(block: Block): block is Table {
  return block.type === 'table';
}

function *walkBlock(block: Block, location: Location): Generator<LocatedNode> {
  if (isParagraph(block)) yield { kind: 'paragraph', node: block, location };
  if (!isTable(block)) return;
  yield { kind: 'table', node: block, location };
  for (const row of block.rows) for (const cell of row.cells) {
    const nested = { ...location, tableId: block.id, rowId: row.id, cellId: cell.id };
    yield { kind: 'cell', node: cell, location: nested };
    for (const child of cell.blocks) yield* walkBlock(child, nested);
  }
}

function sectionEnd(word: DocxReadAst['word'], index: number): number {
  return index === word.sections.length - 1 ? word.blocks.length : word.sections[index]!.endBlockIndex;
}

function *walkBody(word: DocxReadAst['word']): Generator<LocatedNode> {
  let sectionIndex = 0;
  for (const [index, block] of word.blocks.entries()) {
    while (sectionIndex < word.sections.length - 1 && index >= sectionEnd(word, sectionIndex)) sectionIndex++;
    yield* walkBlock(block, { sectionId: word.sections[sectionIndex]?.id });
  }
}

function boundedInteger(value: unknown, label: string, min: number, max: number, defaultValue: number): number {
  if (value === undefined) return defaultValue;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < min || value > max) {
    throw new RangeError(`Word 读取参数 ${label} 必须是 ${min} 至 ${max} 之间的整数`);
  }
  return value;
}

function splitsCharacter(text: string, index: number): boolean {
  const before = text.charCodeAt(index - 1);
  const after = text.charCodeAt(index);
  return before >= 0xD800 && before <= 0xDBFF && after >= 0xDC00 && after <= 0xDFFF;
}

function brief(text: string | undefined, limit = 160): string | undefined {
  if (text === undefined || text.length <= limit) return text;
  return text.slice(0, limit - Number(splitsCharacter(text, limit))) + '…';
}

function summarizeBlock(block: Block) {
  if (isParagraph(block)) return { type: block.type, id: block.id, preview: brief(block.text),
    length: block.text.length, styleId: block.styleId, outlineLevel: block.outlineLevel };
  if (isTable(block)) return { type: block.type, id: block.id, caption: brief(block.caption),
    rowCount: block.rows.length, columnCount: block.columnWidths.length };
  return { type: block.type, id: block.id, preview: brief(block.text) };
}

function summarizeSection(section: Section, endBlockIndex: number) {
  const stories = (items: readonly Story[] = []) => items.map(story => ({
    type: story.type, partPath: story.partPath, inherited: story.inherited === true,
    paragraphCount: story.textParagraphs?.length ?? 0,
    preview: brief(story.textParagraphs?.[0]?.[0]),
  }));
  return {
    id: section.id, startBlockIndex: section.startBlockIndex, endBlockIndex,
    pageLayout: pickProperties(section.pageLayout, ['width', 'height', 'orientation', 'margins', 'gutter', 'sectionStart', 'pageNumberStart']),
    differentFirstPage: section.differentFirstPage === true, headers: stories(section.headers), footers: stories(section.footers),
  };
}

function arrayPage<T, V>(items: readonly T[], offset: number, limit: number, summarize: (item: T, index: number) => V) {
  const end = Math.min(offset + limit, items.length);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined,
    items: items.slice(offset, end).map((item, index) => summarize(item, offset + index)) };
}

function scanPage<T>(found: Iterable<T>, offset: number, limit: number) {
  const items: T[] = [];
  let index = 0;
  for (const item of found) {
    if (index++ < offset) continue;
    if (items.length === limit) return { offset, nextOffset: offset + limit, items };
    items.push(item);
  }
  return { offset, items };
}

function *headings(word: DocxReadAst['word']) {
  for (const entry of walkBody(word)) {
    if (entry.kind !== 'paragraph' || entry.node.outlineLevel === undefined || !entry.node.text.trim()) continue;
    yield { ...summarizeBlock(entry.node), ...entry.location };
  }
}

function *matches(word: DocxReadAst['word'], query: string) {
  const literal = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), 'giu');
  for (const entry of walkBody(word)) {
    if (entry.kind !== 'paragraph') continue;
    const { id, text } = entry.node;
    for (const match of text.matchAll(literal)) {
      const startOffset = match.index;
      yield { paragraphId: id, ...entry.location, startOffset, endOffset: startOffset + match[0].length, text: match[0] };
    }
  }
}

function readParagraph(paragraph: Paragraph, offset: number, limit: number) {
  const { text } = paragraph;
  if (offset > text.length || splitsCharacter(text, offset)) {
    throw new RangeError('Word 段落读取偏移超出范围或位于字符中间');
  }
  let endOffset = Math.min(text.length, offset + limit);
  if (splitsCharacter(text, endOffset)) endOffset += endOffset === offset + 1 ? 1 : -1;
  const runs = [];
  let cursor = 0;
  for (const run of paragraph.runs) {
    const start = cursor;
    cursor += run.text.length;
    if (cursor <= offset || !run.text.length) continue;
    if (start >= endOffset) break;
    if (runs.length >= 64 && !splitsCharacter(text, start)) {
      endOffset = start;
      break;
    }
    const from = Math.max(start, offset);
    const to = Math.min(cursor, endOffset);
    runs.push({
      startOffset: from, endOffset: to, text: text.slice(from, to),
      ...pickProperties(run, textProperties), revision: run.revision && { id: run.revision.id, type: run.revision.type },
    });
  }
  return {
    type: paragraph.type, id: paragraph.id, styleId: paragraph.styleId, outlineLevel: paragraph.outlineLevel,
    length: text.length, startOffset: offset, endOffset, text: text.slice(offset, endOffset),
    nextOffset: endOffset < text.length ? endOffset : undefined, runs,
    paragraphFormat: pickProperties(paragraph.paragraphFormat, paragraphProperties),
  };
}

function readTable(table: Table, offset: number, limit: number, column?: number) {
  return {
    table: summarizeBlock(table),
    ...arrayPage(table.rows, offset, limit, (row, index) => ({
      id: row.id, row: index + 1, gridBefore: row.gridBefore, gridAfter: row.gridAfter,
      cells: row.cells.filter(cell => column === undefined
        || column > cell.gridColumnIndex && column <= cell.gridColumnIndex + (cell.colSpan ?? 1))
        .map(cell => ({
          id: cell.id, column: cell.gridColumnIndex + 1, colSpan: cell.colSpan, verticalMerge: cell.verticalMerge,
          blockCount: cell.blocks.length, firstBlock: cell.blocks[0] && summarizeBlock(cell.blocks[0]),
        })),
    })),
  };
}

function readSelection(ast: DocxReadAst, request: Fields, scope: typeof scopes[number]): Fields {
  const { word } = ast;
  const { id, query } = request;
  const objectScope = docxObjectScopes.find(value => value === scope);
  if (id !== undefined && (typeof id !== 'string' || !id || !objectScope && !identifiers.has(scope) && scope !== 'package')
    || id === undefined && identifiers.has(scope)) {
    throw new TypeError(`Word ${scope} 读取${identifiers.has(scope) ? '需要' : '无需'}节点 id`);
  }
  if (scope === 'search' ? typeof query !== 'string' || !query.trim() || query.length > 512 : query !== undefined) {
    throw new TypeError(scope === 'search' ? 'Word 搜索需要 1 至 512 个字符的 query' : 'query 只用于 Word 搜索');
  }
  if (scope !== 'table' && request.column !== undefined) throw new TypeError('column 只用于读取 Word 表格');
  const offset = boundedInteger(request.offset, 'offset', 0, Number.MAX_SAFE_INTEGER, 0);
  const limit = boundedInteger(request.limit, 'limit', 1, scope === 'paragraph' ? 8000 : 100,
    scope === 'paragraph' ? 1600 : scope === 'table' ? 6 : 24);
  if (scope === 'package') return readDocxPackageView(ast, id as string | undefined, offset, limit);
  if (objectScope) return readDocxAgentObjects(word, objectScope, id as string | undefined, offset, limit);
  if (scope === 'overview') return {
    blockCount: word.blocks.length, trackChanges: word.trackChanges === true, revisionCount: word.revisions?.length ?? 0,
    ...arrayPage(word.sections, offset, limit, (section, index) => summarizeSection(section, sectionEnd(word, index))),
  };
  if (scope === 'body') return arrayPage(word.blocks, offset, limit, summarizeBlock);
  if (scope === 'outline') return scanPage(headings(word), offset, limit);
  if (scope === 'search') return scanPage(matches(word, query as string), offset, limit);
  const normalized = (id as string).toLowerCase();
  if (scope === 'section') {
    const index = word.sections.findIndex(section => section.id.toLowerCase() === normalized);
    const section = word.sections[index];
    if (!section) throw new Error(`当前 Word AST 中没有分节节点 ${id}`);
    const end = sectionEnd(word, index);
    return { section: summarizeSection(section, end),
      ...arrayPage(word.blocks.slice(section.startBlockIndex, end), offset, limit, summarizeBlock) };
  }
  for (const entry of walkBody(word)) {
    if (entry.kind !== scope || entry.node.id.toLowerCase() !== normalized) continue;
    if (entry.kind === 'paragraph') return { ...entry.location, ...readParagraph(entry.node, offset, limit) };
    if (entry.kind === 'cell') return { ...entry.location, ...arrayPage(entry.node.blocks, offset, limit, summarizeBlock) };
    return { ...entry.location, ...readTable(entry.node, offset, limit, request.column === undefined
      ? undefined : boundedInteger(request.column, 'column', 1, entry.node.columnWidths.length, 1)) };
  }
  throw new Error(`当前 Word AST 中没有 ${scope} 节点 ${id}`);
}

export function readDocxAgentView(ast: DocxReadAst, selector: unknown) {
  if (!selector || typeof selector !== 'object' || Array.isArray(selector)) throw new TypeError('Word 读取范围必须是对象');
  const request = selector as Fields;
  const scope = scopes.find(value => value === request.scope);
  if (!scope) throw new TypeError('Word 读取范围必须指定有效的 scope');
  return { kind: 'docx.ast-selection', word: { scope, ...readSelection(ast, request, scope) } };
}
