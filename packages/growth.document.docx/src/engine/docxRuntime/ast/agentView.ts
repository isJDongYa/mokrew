import { docxReadScopes as scopes, docxReviewModes, wordReadSelectorSchema } from '@mokrew/contracts/docx-read';
import { checkDocxReference, docxNodeReference } from '@mokrew/contracts/docx-reference';
import { wordFormatSources } from './formatSources.js';
import { assertDocxProjection } from './projectionBinding.js';
import { docxReadingOrder } from './readingOrder.js';
import { currentDocxLayout, matchingDocxLayout, readDocxLayout } from './layout.js';
import { graphemeBoundary, graphemePageEnd, splitsCharacter } from './textPositions.js';
import { docxRead, docxStage } from '../diagnostics.js';
import { wordLogicalGrid } from './tableGrid.js';
import { wordStories } from './wordStories.js';
import { createHash } from 'node:crypto';
import { docxObjectScopes, readDocxAgentObjects } from './agentObjects.js';
import type { DocxAgentDrawing, DocxAgentObjectWord } from './agentObjects.js';
import { readDocxPackageView, type DocxPackageView } from './packageView.js';

const sha256Hex = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex');
type Fields = Record<string, unknown>;

type Run = Fields & { text: string; image?: DocxAgentDrawing; revision?: { id?: string; type?: string } };
type Paragraph = Fields & {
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
  container: Parameters<typeof wordStories>[1];
  word: Omit<DocxAgentObjectWord, 'blocks'> & {
    blocks: readonly Block[]; sections: readonly Section[]; trackChanges?: boolean; revisions?: readonly unknown[];
  };
};
type Location = { storyId?: string; storyKind?: string; partPath?: string; sectionId?: string; tableId?: string; rowId?: string; cellId?: string };
type LocatedNode = { kind: 'paragraph'; node: Paragraph; location: Location }
  | { kind: 'table'; node: Table; location: Location }
  | { kind: 'cell'; node: Cell; location: Location };


const identifiers = new Set(['section', 'paragraph', 'table', 'cell']);
const paragraphProperties = ['alignment', 'leftIndent', 'rightIndent', 'startIndent', 'endIndent', 'firstLineIndent',
  'hangingIndent', 'spaceBefore', 'spaceAfter', 'lineSpacing', 'lineRule', 'keepWithNext', 'keepLines', 'widowControl', 'contextualSpacing', 'spaceBeforeAuto', 'spaceAfterAuto',
  'spaceBeforeLines', 'spaceAfterLines', 'hangingChars', 'firstLineChars', 'bidi', 'kinsoku', 'overflowPunctuation', 'pageBreakBefore',
  'numberingId', 'numberingLevel'];
const textProperties = ['bold', 'italic', 'strike', 'underline', 'underlineStyle', 'fontFamily', 'fontSize',
  'asciiFont', 'highAnsiFont', 'eastAsiaFont', 'complexScriptFont', 'complexScriptFontSize', 'fontHint', 'rightToLeft',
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

function *matches(nodes: Iterable<LocatedNode>, query: string, reviewMode:unknown, signal?: AbortSignal) {
  const literal = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), 'giu');
  for (const entry of nodes) {
    signal?.throwIfAborted();
    if (entry.kind !== 'paragraph') continue;
    const { id, text } = entry.node;
    for (const match of text.matchAll(literal)) {
      signal?.throwIfAborted();
      const startOffset = match.index;
      const endOffset = startOffset + match[0].length;
      const { tableId, rowId, cellId, storyId = 'word:story:body' } = entry.location;
      const before = Math.max(0, startOffset - 40), after = Math.min(text.length, endOffset + 40);
      const editableBoundary = graphemeBoundary(text,startOffset) && graphemeBoundary(text,endOffset);
      const restriction = !editableBoundary ? 'grapheme' : storyId !== 'word:story:body' ? 'story'
        : reviewMode === 'original' || reviewMode === 'final' ? 'review-view'
        : entry.node.runs.some(run => run.revision || run.href || run.fieldId || run.image || run.math || run.noteReference)
          ? 'structured-paragraph' : undefined;
      yield { paragraphId: id, storyId, ...entry.location, startOffset, endOffset, text: match[0],
        offsetUnit:'utf-16', expectedText:match[0], editableBoundary,
        replacementCandidate: !restriction, ...(restriction ? { restriction } : {}),
        target: { kind: 'paragraph', storyId, tableId, rowId, cellId },
        prefix: text.slice(before + Number(splitsCharacter(text, before)), startOffset),
        suffix: text.slice(endOffset, after - Number(splitsCharacter(text, after))) };
    }
  }
}

function readParagraph(paragraph: Paragraph, offset: number, limit: number) {
  const { text } = paragraph;
  if (offset > text.length || !graphemeBoundary(text,offset)) {
    throw new RangeError('Word 段落读取偏移超出范围或位于字符中间');
  }
  let endOffset = graphemePageEnd(text,offset,offset+limit);
  const runs = [];
  const objects = [];
  let cursor = 0;
  let objectsTruncated = false;
  for (const [index,run] of paragraph.runs.entries()) {
    const start = cursor;
    cursor += run.text.length;
    if (!run.text.length && start>=offset && (start<endOffset || start===endOffset && endOffset===text.length)
      && (run.image || run.noteReference || run.math || run.equation || run.fieldId)) {
      if(objects.length<64) objects.push({ offset:start, runIndex:index, drawingId:run.image?.drawingId,
        resourceId:(run.image as Fields | undefined)?.resourceId, noteReference:run.noteReference, fieldId:run.fieldId,
        kind:run.image?'drawing':run.noteReference?'note':run.fieldId?'field':'equation' });
      else objectsTruncated = true;
    }
    if (cursor <= offset || !run.text.length) continue;
    if (start >= endOffset) break;
    if (runs.length >= 64 && graphemeBoundary(text,start)) {
      endOffset = start;
      break;
    }
    const from = Math.max(start, offset);
    const to = Math.min(cursor, endOffset);
    runs.push({
      startOffset: from, endOffset: to, text: text.slice(from, to),
      ...pickProperties(run, textProperties), directFormat: run.directFormat,
      formatSources: wordFormatSources(paragraph, run, textProperties),
      fontReferences: run.fontReferences, language: run.language, fieldId: run.fieldId,
      drawingId: run.image?.drawingId, noteReference: run.noteReference, revision: run.revision && { id: run.revision.id, type: run.revision.type },
    });
  }
  return {
    type: paragraph.type, id: paragraph.id, styleId: paragraph.styleId, outlineLevel: paragraph.outlineLevel,
    interval: 'half-open', length: text.length, startOffset: offset, endOffset, text: text.slice(offset, endOffset),
    nextOffset: endOffset < text.length ? endOffset : undefined, runs,
    ...(objects.length ? {objects:objects.filter(obj=>obj.offset<endOffset || endOffset===text.length),objectsTruncated} : {}),
    offsetUnit: 'utf-16', directParagraphFormat: paragraph.directParagraphFormat,
    drawingId: paragraph.drawingId, ordinal: paragraph.ordinal, parentContentControlId: paragraph.parentContentControlId,
    paragraphFormat: pickProperties(paragraph.paragraphFormat, paragraphProperties),
    formatSources: wordFormatSources(paragraph, undefined, paragraphProperties),
  };
}

function readTable(table: Table, offset: number, limit: number, column?: number) {
  const {slots,problems} = wordLogicalGrid(table);
  return {
    ...(problems.length ? { gridIssues:problems.slice(0,100), gridIssueCount:problems.length } : {}),
    table: summarizeBlock(table),
    ...arrayPage(table.rows, offset, limit, (row, index) => ({
      id: row.id, row: index + 1, gridBefore: row.gridBefore, gridAfter: row.gridAfter,
      cells: row.cells.filter(cell => column === undefined
        || column > cell.gridColumnIndex && column <= cell.gridColumnIndex + (cell.colSpan ?? 1))
        .map(cell => ({
          id: cell.id, column: cell.gridColumnIndex + 1, colSpan: cell.colSpan, verticalMerge: cell.verticalMerge,
          masterCellId: slots.get(cell.id)?.masterCellId, rowSpan: slots.get(cell.id)?.rowSpan,
          blockCount: cell.blocks.length, firstBlock: cell.blocks[0] && summarizeBlock(cell.blocks[0]),
        })),
    })),
  };
}

const otherScopes = new Set(['stories', 'bookmarks', 'drawings', 'equations', 'revisions', 'resources', 'fonts']);
type StoryIndex = { list: ReturnType<typeof wordStories>; blocks: Map<string, Block[]> };
const indexes = new WeakMap<DocxReadAst, StoryIndex>();
function storyIndex(ast: DocxReadAst): StoryIndex {
  let value = indexes.get(ast);
  if (value) return value;
  const blocks = new Map();
  const list = wordStories(ast.word as unknown as Parameters<typeof wordStories>[0],
    ast.container, blocks);
  value = { list, blocks };
  indexes.set(ast, value);
  return value;
}

function *walkSelected(ast: DocxReadAst, storyId?: string): Generator<LocatedNode> {
  if (!storyId) return yield* walkBody(ast.word);
  const { list, blocks } = storyIndex(ast);
  if (storyId !== '*' && !blocks.has(storyId)) throw new Error('Word 文本区域不存在');
  for (const story of list) {
    if (storyId !== '*' && storyId !== story.id) continue;
    const loc = { storyId: story.id, storyKind: story.kind, partPath: story.partPath };
    if (story.kind === 'body') {
      for (const entry of walkBody(ast.word)) yield { ...entry, location: { ...entry.location, ...loc } };
    } else {
      for (const block of blocks.get(story.id)!) yield* walkBlock(block, loc);
    }
  }
}

// Index only the requested story. The index belongs to a single immutable
// snapshot. A revision with new blocks cannot hit an old table or cell.
type Lookup = Map<string,LocatedNode | null>;
// Header/footer blocks can be shared across many immutable body edits. Their
// lookup locations depend on the part and story ID, never on the body version.
const addresses = new WeakMap<object,Map<string,Lookup>>();
function lookup(ast:DocxReadAst, storyId:string | undefined, kind:string, normalized:string, signal?:AbortSignal) {
  const storyKey = storyId ?? '';
  const parts = storyId && /^word:story:(header|footer):/u.test(storyId) ? storyIndex(ast).blocks.get(storyId) : undefined;
  const owner = parts && Object.isFrozen(parts) ? parts : ast;
  const byStory = addresses.get(owner) ?? new Map<string,Lookup>();
  let nodes = byStory.get(storyKey);
  if (!nodes) {
    nodes = new Map();
    for (const entry of walkSelected(ast,storyId)) {
      signal?.throwIfAborted();
      const key = entry.kind + '/' + entry.node.id.toLowerCase();
      nodes.set(key,nodes.has(key) ? null : entry);
    }
    docxStage('index-nodes',nodes.size);
    signal?.throwIfAborted();
    if (Object.isFrozen(ast)) {
      byStory.set(storyKey,nodes);
      addresses.set(owner,byStory);
    }
  } else docxStage('query-hit',kind);
  const result = nodes.get(kind + '/' + normalized);
  if (result === null) throw Object.assign(new Error('当前 Word AST 的节点 ID 不唯一，请重新定位'),{code:'docx-ambiguous-reference'});
  return result;
}

// Expose operations supported by the native model. Actual edits still
// resolve the snapshot, document protection and locks at transaction time.
function describeObject(object: Fields, location: Location, equation: boolean) {
  const kind = equation ? 'equation' : String(object.drawingKind ?? (object.type === 'image' ? 'image' : 'retained'));
  const commands: Record<string, string[]> = {
    image: ['word.setImageProperties','word.replaceImage'],
    chart: ['word.updateChart'], diagram: ['word.updateDiagram','word.refreshDiagramDrawing'],
    ink: ['word.updateInk'], 'text-box': ['word.updateDrawing'], shape: ['word.updateDrawing'],
    equation: ['word.editMathSlot', ...(typeof object.linear === 'string' ? ['word.writeMathLinear'] : [])],
    'embedded-object': object.previewResourceId ? ['word.setEmbeddedObjectPreview'] : [],
  };
  const editable = location.storyKind === 'body' && (equation || !!object.drawingId);
  const operations = editable ? commands[kind] ?? [] : [];
  const access = kind === 'embedded-object' || kind === 'retained' ? 'preserve'
    : operations.length ? 'editable' : 'read-only';
  return { ...object, ...location, objectKind:kind, access, operations,
    ...(object.partPath ? { objectPartPath:object.partPath } : {}),
    ...(kind === 'embedded-object' ? { previewOnly: true } : {}) };
}

function *separateDrawings(blocks: readonly Block[], location: Location): Generator<Fields> {
  for (const block of blocks) {
    if (isTable(block)) {
      for (const row of block.rows) for (const cell of row.cells) {
        yield* separateDrawings(cell.blocks, { ...location, tableId:block.id, rowId:row.id, cellId:cell.id });
      }
    } else if (block.type === 'drawing' || block.type === 'image') {
      const object = block as Fields;
      if (object.inParagraph) continue;
      yield { ...describeObject(object,location,false), id: object.drawingId ?? object.id,
        paragraphId:object.anchorParagraphId };
    }
  }
}

function readAdditional(ast: DocxReadAst, scope: string, id: string | undefined, offset: number, limit: number) {
  if (scope === 'stories') {
    const { list, blocks } = storyIndex(ast);
    if (!id) return arrayPage(list, offset, limit, ({ blockIds, ...story }) => ({ ...story, blockCount: blockIds.length }));
    const story = list.find(s => s.id === id);
    if (!story) throw new Error('Word 文本区域不存在');
    const { blockIds, ...info } = story;
    return { story: info, ...arrayPage(blocks.get(id)!, offset, limit, summarizeBlock) };
  }
  const word = ast.word as unknown as Record<string, Fields[]>;
  const items: Fields[] = [];
  if (scope === 'resources') {
    const preview = (ast as unknown as { preview: { resources: Record<string, Fields> } }).preview;
    for (const [path, resource] of Object.entries(preview.resources)) items.push({ ...resource, id: resource.id ?? path, path });
  } else if (scope === 'revisions') {
    const ownership = new Map<string,Fields[]>();
    const add = (owner:Fields,location:Fields) => {
      if (!Array.isArray(owner.reviewMarkers)) return;
      for (const marker of owner.reviewMarkers) {
        const key = marker.type + '/' + marker.id;
        const locations = ownership.get(key) ?? [];
        locations.push(location);
        ownership.set(key,locations);
      }
    };
    for (const entry of walkBody(ast.word)) {
      if (entry.kind !== 'table') continue;
      const tableId = entry.node.id;
      add(entry.node,{tableId});
      for (const row of entry.node.rows) {
        const rowId = row.id;
        add(row,{tableId,rowId});
        for (const cell of row.cells) add(cell,{tableId,rowId,cellId:cell.id});
      }
    }
    for (const revision of word.revisions ?? []) {
      const locations = ownership.get(revision.type + '/' + revision.id);
      items.push(locations ? {...revision,locations} : {...revision});
    }
  } else if (scope === 'drawings' || scope === 'equations') {
    for (const entry of walkSelected(ast, '*')) {
      if (entry.kind !== 'paragraph') continue;
      let cursor = 0;
      for (const [index, run] of entry.node.runs.entries()) {
        const detail = (scope === 'drawings' ? run.image : run.math ?? run.equation) as Fields | undefined;
        if (detail) items.push({ ...describeObject(detail,entry.location,scope === 'equations'),
          id:detail.drawingId ?? detail.id ?? entry.node.id + ':' + index,
          paragraphId:entry.node.id, startOffset:cursor, endOffset:cursor+run.text.length });
        cursor += run.text.length;
      }
    }
    if (scope === 'drawings') {
      const {list,blocks} = storyIndex(ast);
      for (const story of list) {
        for (const item of separateDrawings(blocks.get(story.id) ?? [], {
          storyId:story.id, storyKind:story.kind, partPath:story.partPath,
        })) items.push(item);
      }
    }
  } else {
    for (const [i, item] of (word[scope] ?? []).entries()) items.push({ ...item, id: String(item.id ?? item.name ?? i) });
  }
  if (id) {
    const selected = items.filter(item => String(item.id) === id);
    if (selected.length !== 1) throw new Error('Word 对象已失效或标识不唯一');
    return { item: selected[0] };
  }
  return arrayPage(items, offset, limit, item => pickProperties(item, ['id', 'name', 'type', 'mimeType', 'path', 'text',
    'partPath', 'storyId', 'paragraphId', 'startParagraphId', 'endParagraphId', 'startOffset', 'endOffset', 'drawingKind', 'resourceId',
    'author','date','pairedRevisionId','moveName','locations','objectPartPath','objectKind','operations',
    'access','width','height','previewOnly','objectResourceId','previewResourceId','relationshipId','graphicUri']));
}

const styleHashes = new WeakMap<object, string>();
const digests = new WeakMap<DocxReadAst, Fields>();
function digest(ast: DocxReadAst) {
  const prior = digests.get(ast);
  if (prior) return prior;
  const paragraphs = [], formatting = [], structure = [];
  for (const entry of walkSelected(ast,'*')) {
    const { storyId, tableId, cellId } = entry.location;
    const item = entry.kind === 'cell' ? [entry.node.gridColumnIndex,entry.node.colSpan,entry.node.verticalMerge]
      : entry.kind === 'table' ? [entry.node.rows.length,entry.node.columnWidths.length] : undefined;
    structure.push([storyId,entry.kind,!!tableId,!!cellId,item]);
  }
  for (const entry of walkSelected(ast, '*')) if (entry.kind === 'paragraph') {
    const { text, runs, styleId, paragraphFormat } = entry.node;
    paragraphs.push([entry.location.storyId, text]);
    formatting.push([styleId, paragraphFormat, runs.map(run => [run.text.length,
      pickProperties(run, textProperties), run.directFormat, run.fontReferences, run.language])]);
  }
  const hash = (value: unknown) => sha256Hex(JSON.stringify(value,
    (name, item) => ['meta','sourceSpan'].includes(name) ? undefined : item));
  const { styleSheet, ...word } = ast.word as Fields;
  let styleHash = '';
  if (styleSheet && typeof styleSheet === 'object') {
    styleHash = styleHashes.get(styleSheet) ?? hash(styleSheet);
    styleHashes.set(styleSheet, styleHash);
  }
  const result = Object.freeze({ algorithm: 'SHA-256', text: hash(paragraphs), paragraphCount: paragraphs.length,
    formatting: hash([formatting, styleHash]), semantic: hash([word, styleHash]),
    structure:hash(structure), relationships:hash(ast.container.relationshipSets) });
  digests.set(ast, result);
  return result;
}

function readSelection(ast: DocxReadAst, request: Fields, scope: typeof scopes[number], snapshotKey?: string, signal?: AbortSignal): Fields {
  const { word } = ast;
  const { id, query, storyId } = request;
  if (storyId !== undefined && (typeof storyId !== 'string' || !storyId.trim() || !['search','paragraph','cell','table'].includes(scope)
    || storyId === '*' && scope !== 'search')) throw new TypeError('Word 读取区域参数 storyId 无效');
  const objectScope = docxObjectScopes.find(value => value === scope);
  if (id !== undefined && (typeof id !== 'string' || !id.trim() || !objectScope && !identifiers.has(scope) && !otherScopes.has(scope) && scope !== 'package')
    || id === undefined && identifiers.has(scope)) {
    throw new TypeError(`Word ${scope} 读取${identifiers.has(scope) ? '需要' : '无需'}节点 id`);
  }
  if (scope === 'search' ? typeof query !== 'string' || !query.trim() || query.length > wordReadSelectorSchema.properties.query.maxLength : query !== undefined) {
    throw new TypeError(scope === 'search' ? 'Word 搜索需要 1 至 512 个字符的 query' : 'query 只用于 Word 搜索');
  }
  if (scope !== 'table' && request.column !== undefined) throw new TypeError('column 只用于读取 Word 表格');
  const offset = boundedInteger(request.offset, 'offset', 0, Number.MAX_SAFE_INTEGER, 0);
  const limit = boundedInteger(request.limit, 'limit', 1, scope === 'paragraph' ? wordReadSelectorSchema.properties.limit.maximum : 100,
    scope === 'paragraph' ? 1600 : scope === 'table' ? 6 : 24);
  if (scope !== 'page' && request.page !== undefined) throw new TypeError('page 只用于纸面页码查询');
  if (scope === 'digest') {
    const layout = snapshotKey && matchingDocxLayout(ast,snapshotKey);
    return {...digest(ast), ...(layout ? { layout:layout.fingerprint } : {})};
  }
  if (scope === 'readingOrder') return { offsetUnit:'utf-16',
    ...scanPage(docxReadingOrder(word as unknown as Parameters<typeof docxReadingOrder>[0],signal),offset,limit) };
  if (scope === 'page' || scope === 'selection') return readDocxLayout(ast, currentDocxLayout(ast, snapshotKey), scope,
    boundedInteger(request.page, 'page', 1, Number.MAX_SAFE_INTEGER, 1), offset, limit);
  if (otherScopes.has(scope)) return readAdditional(ast, scope, id as string | undefined, offset, limit);
  if (scope === 'package') return readDocxPackageView(ast, id as string | undefined, offset, limit);
  if (objectScope) return readDocxAgentObjects(word, objectScope, id as string | undefined, offset, limit);
  if (scope === 'overview') return {
    blockCount: word.blocks.length, trackChanges: word.trackChanges === true, revisionCount: word.revisions?.length ?? 0,
    ...arrayPage(word.sections, offset, limit, (section, index) => summarizeSection(section, sectionEnd(word, index))),
  };
  if (scope === 'body') return arrayPage(word.blocks, offset, limit, summarizeBlock);
  if (scope === 'outline') return scanPage(headings(word), offset, limit);
  if (scope === 'search') return scanPage(matches(walkSelected(ast, storyId as string | undefined), query as string,request.reviewMode,signal), offset, limit);
  const normalized = (id as string).toLowerCase();
  if (scope === 'section') {
    const index = word.sections.findIndex(section => section.id.toLowerCase() === normalized);
    const section = word.sections[index];
    if (!section) throw new Error(`当前 Word AST 中没有分节节点 ${id}`);
    const end = sectionEnd(word, index);
    return { section: summarizeSection(section, end),
      ...arrayPage(word.blocks.slice(section.startBlockIndex, end), offset, limit, summarizeBlock) };
  }
  const entry = lookup(ast,storyId as string | undefined,scope,normalized,signal);
  if (entry) {
    if (entry.kind === 'paragraph') return { ...entry.location, ...readParagraph(entry.node, offset, limit) };
    if (entry.kind === 'cell') return { ...entry.location, ...arrayPage(entry.node.blocks, offset, limit, summarizeBlock) };
    return { ...entry.location, ...readTable(entry.node, offset, limit, request.column === undefined
      ? undefined : boundedInteger(request.column, 'column', 1, entry.node.columnWidths.length, 1)) };
  }
  throw new Error(`当前 Word AST 中没有 ${scope} 节点 ${id}`);
}

// Keep the blocks/sections shape used by older callers while bounding the
// initial read. Every continuation is a regular, revision-bound AST query.
export function readDocxAgentOverview(ast:DocxReadAst, snapshotKey?:string, signal?:AbortSignal) {
  return docxRead('default', () => {
    assertDocxProjection(ast);
    return overviewFromAst(ast, snapshotKey, signal);
  });
}

function overviewFromAst(ast:DocxReadAst, snapshotKey?:string, signal?:AbortSignal) {
  const read = (scope:string) => readDocxAgentView(ast,{scope},snapshotKey,signal).word as Fields;
  const overview = read('overview'), outline = read('outline'), body = read('body');
  let truncated = [overview,outline,body].some(page => page.nextOffset !== undefined);
  const blocks = ast.word.blocks.slice(0,(body.items as unknown[]).length).map(block => {
    signal?.throwIfAborted();
    if (isParagraph(block)) {
      const paragraph = readParagraph(block,0,1600);
      if (paragraph.nextOffset !== undefined) truncated = true;
      return paragraph;
    }
    if (isTable(block)) {
      const result = readTable(block,0,6);
      if (result.nextOffset !== undefined) truncated = true;
      const rows = result.items.map(row => {
        if (row.cells.length > 32) truncated = true;
        return {...row,cells:row.cells.slice(0,32),cellCount:row.cells.length};
      });
      return {...result.table,rows,nextOffset:result.nextOffset};
    }
    if (block.text && block.text.length>160) truncated = true;
    return summarizeBlock(block);
  });
  return {kind:'office',format:'docx',officeKind:'word',word:{
    ...overview, sections:overview.items, blocks, outline:outline.items,
    partial:true, truncated, trackChanges:ast.word.trackChanges === true,
    continuation:{sections:overview.nextCursor, outline:outline.nextCursor, body:body.nextCursor},
  }};
}

export function readDocxAgentView(ast: DocxReadAst, selector: unknown, snapshotKey?: string, signal?:AbortSignal) {
  signal?.throwIfAborted();
  if (!selector || typeof selector !== 'object' || Array.isArray(selector)) throw new TypeError('Word 读取范围必须是对象');
  const request = { ...selector } as Fields;
  for (const key of Object.keys(request)) {
    if (!Object.hasOwn(wordReadSelectorSchema.properties,key))
      throw new TypeError('未知 Word 读取参数 ' + key);
  }
  if (request.reviewMode !== undefined && !docxReviewModes.some(mode => mode === request.reviewMode))
    throw new TypeError('Word reviewMode 只允许 ' + docxReviewModes.join('、'));
  checkDocxReference(request.nodeRef,snapshotKey,request.scope as string,request.id,request.storyId,request.reviewMode);
  const layout = request.scope === 'page' || request.scope === 'selection' ? currentDocxLayout(ast, snapshotKey) : undefined;
  const cursorFor = (offset: number) => String(offset) + '.' + sha256Hex(Buffer.from(JSON.stringify([
    snapshotKey, request.scope, request.id, request.storyId, request.reviewMode, request.query, request.column, request.page,
    layout?.fingerprint, request.scope === 'selection' ? layout?.selection : undefined, offset,
  ])));
  if (request.cursor !== undefined) {
    if (typeof request.cursor !== 'string' || request.cursor.length > wordReadSelectorSchema.properties.cursor.maxLength)
      throw new TypeError('Word cursor 需要至多 96 位的续读令牌');
    const offset = Number(request.cursor.split('.')[0]);
    if (request.offset !== undefined || !snapshotKey || !Number.isSafeInteger(offset) || offset < 0 || cursorFor(offset) !== request.cursor)
      throw new Error('Word 续读位置与当前版本或读取范围不匹配，请重新读取');
    request.offset = offset;
  }
  const scope = scopes.find(value => value === request.scope);
  if (!scope) throw new TypeError('Word 读取范围必须指定有效的 scope，可选 ' + scopes.join('、'));
  docxStage('read-query', scope);
  signal?.throwIfAborted();
  const result = docxRead(scope, () => {
    assertDocxProjection(ast);
    return readSelection(ast, request, scope, snapshotKey, signal);
  });
  signal?.throwIfAborted();
  const nextOffset = result.nextOffset;
  const ref = (id:string) => docxNodeReference(snapshotKey!,scope,id,request.storyId as string|undefined,
    request.reviewMode as string|undefined);
  const refs = snapshotKey && typeof request.id === 'string' ? {nodeRef:ref(request.id)}
    : snapshotKey && scope === 'resources' && Array.isArray(result.items) ? {
      items:result.items.map(item=>({...item,nodeRef:ref(item.id)})),
    } : {};
  return { kind: 'docx.ast-selection', word: { scope, ...result, ...refs,
    ...(snapshotKey && typeof nextOffset === 'number' ? { nextCursor: cursorFor(nextOffset) } : {}) } };
}
