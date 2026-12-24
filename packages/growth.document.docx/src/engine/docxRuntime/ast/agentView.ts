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
import { optionalField, isObject, itemAt, isList } from '@mokrew/contracts/field-values';
import { wordReadOnlyPermission } from '@mokrew/docx-shared/permissions';
import { literalWordSearch, wordSearchRanges } from '@mokrew/docx-shared/search';
import { checkDocxReadScope,type DocxReadAccess } from './access.js';
import { wordLogicalRevisions, wordRevisionMembers } from '@mokrew/docx-shared/revision-selection';
import { docxReadScopes as scopes, docxReviewModes, wordReadSelectorSchema } from '@mokrew/contracts/docx-read';
import { checkDocxReference, docxNodeReference } from '@mokrew/contracts/docx-reference';
import { packageDependencies, preservationDigest } from './preservation.js';
import { wordFormatOwners, wordFormatSources } from './formatSources.js';
import { assertDocxProjection } from './projectionBinding.js';
import { docxReadingOrder } from './readingOrder.js';
import { readDocxPageFields, currentDocxLayout, matchingDocxLayout, readDocxLayout } from './layout.js';
import { graphemeBoundary, graphemePageEnd, splitsCharacter } from './textPositions.js';
import { docxRead, docxStage } from '../diagnostics.js';
import { wordLogicalGrid } from './tableGrid.js';
import { wordStories } from './wordStories.js';
import { createHash } from 'node:crypto';
import { docxObjectScopes, readDocxAgentObjects } from './agentObjects.js';
import type { DocxAgentDrawing } from './agentObjects.js';
import { readDocxPackageView } from './packageView.js';

const sha256Hex = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex');
type Fields = Record<string, unknown>;
function fieldsOf(value: unknown) { return isObject(value) ? value : undefined }

type Run = Fields & { text: string; ruby?:import('./wordModel.js').Ruby; image?: DocxAgentDrawing; revision?: { id?: string; type?: string } };
type ListLevel = Fields & {index:number};
type ListSource = {
  partPath:string|undefined;
  instances:readonly {id:string;abstractId:string;linkedNumberingId?:string;
    overrides:readonly {index:number;level?:ListLevel;startOverride?:number}[]}[];
  abstracts:readonly {id:string;levels:readonly ListLevel[];numberingStyleLink?:string}[];
};
type Paragraph = Fields & {
  type: 'paragraph'; id: string; text: string; runs: readonly Run[];
  outlineLevel?: number; styleId?: string; paragraphFormat?: Fields;
};
type Cell = {
  reviewMarkers?:readonly {type:string;id:string}[];
  id: string; parentContentControlId?: string; gridColumnIndex: number; colSpan?: number; verticalMerge?: string; blocks: readonly Block[];
};
type Row = { id: string; reviewMarkers?:readonly {type:string;id:string}[]; paraId?: string; textId?: string; parentContentControlId?: string; repeatHeader?: boolean; gridBefore?: number; gridAfter?: number; cells: readonly Cell[] };
type Table = {
  reviewMarkers?:readonly {type:string;id:string}[];
  type: 'table'; id: string; parentContentControlId?: string; caption?: string; columnWidths: readonly number[]; rows: readonly Row[];
};
type Block = Paragraph | Table | { type: string; id?: string; recovery?: {state:string}; text?: string; drawingId?: string; anchorParagraphId?: string };
type Story = { type: string; partPath: string; inherited?: boolean; textParagraphs?: readonly (readonly string[])[];
  watermarks?: readonly (Fields & {text?:string})[] };
type Section = {
  id: string; startBlockIndex: number; endBlockIndex: number; pageLayout: Fields;
  differentFirstPage?: boolean; headers?: readonly Story[]; footers?: readonly Story[];
};
export type DocxReadAst = import('../wordTypes.js').WordSessionSnapshot;
type Location = { tablePath?: string[]; storyId?: string; storyKind?: string; partPath?: string; sectionId?: string; tableId?: string; rowId?: string; cellId?: string };
type LocatedNode = { kind: 'paragraph'; node: Paragraph; location: Location }
  | { kind: 'table'; node: Table; location: Location }
  | { kind: 'cell'; node: Cell; location: Location; table: Table };


const identifiers = new Set(['section', 'paragraph', 'table', 'cell']);
const paragraphProperties = ['alignment', 'leftIndent', 'rightIndent', 'startIndent', 'endIndent', 'firstLineIndent',
  'hangingIndent', 'mirrorIndents', 'spaceBefore', 'spaceAfter', 'lineSpacing', 'lineRule', 'keepWithNext', 'keepLines', 'widowControl', 'contextualSpacing', 'spaceBeforeAuto', 'spaceAfterAuto',
  'spaceBeforeLines', 'spaceAfterLines', 'leftChars', 'rightChars', 'startChars', 'endChars', 'hangingChars', 'firstLineChars', 'bidi', 'wordWrap', 'kinsoku', 'overflowPunctuation', 'pageBreakBefore',
  'topLinePunctuation', 'autoSpaceEastAsianLatin', 'autoSpaceEastAsianNumber', 'suppressAutoHyphens',
  'numberingId', 'numberingLevel', 'tabStops', 'borders', 'shading', 'textDirection', 'dropCap', 'suppressLineNumbers'];
const textProperties = ['bold', 'italic', 'strike', 'underline', 'underlineStyle', 'underlineColor', 'fontFamily', 'fontSize',
  'asciiFont', 'highAnsiFont', 'eastAsiaFont', 'complexScriptFont', 'complexScriptFontSize', 'fontHint', 'rightToLeft',
  'color', 'themeColor', 'themeShade', 'themeTint', 'highlight', 'highlightName', 'styleId', 'href', 'linkTip', 'linkHistory', 'fieldId',
  'verticalAlign', 'complexBold', 'complexItalic', 'complexScript', 'hidden', 'capitalization', 'snapToGrid',
  'language', 'eastAsiaLanguage', 'bidiLanguage', 'characterSpacing', 'characterScale', 'position', 'kerning', 'openType', 'openTypeEnabled',
  'scaling', 'fitWidth', 'border', 'eastAsianLayout', 'emphasis', 'doubleStrike', 'glyphFill', 'glyphOutline', 'glyphShadow', 'glyphReflection', 'glyphGlow', 'glyphDepth'] as const;

function pickProperties(record: Fields | undefined, keys: readonly string[]): Fields {
  return Object.fromEntries(keys.flatMap(key => record?.[key] === undefined ? [] : [[key, record[key]]]));
}

// Report only the requested level. A start override and a replacement
// definition are separate sources, even when they occur on the same list.
function listSources(sheet:ListSource|undefined, paragraph:Paragraph) {
  if (!sheet || !paragraph.numberingId) return;
  const index = paragraph.numberingLevel ?? 0;
  const instance = sheet.instances.find(item=>item.id===paragraph.numberingId);
  if (!instance) return;
  const level = (item?:Fields) => item && ({
    ...pickProperties(item,['index','format','customFormat','levelText','start','restartAfterLevel','legal',
      'suffix','alignment','paragraphStyleId','legacy']),
    paragraphFormat:pickProperties(fieldsOf(item.paragraphFormat),paragraphProperties),
    textStyle:pickProperties(fieldsOf(item.textStyle),textProperties),
    ...(item.picture?{picture:pickProperties(fieldsOf(item.picture),['id','resourceId','width','height'])}:{}),
  });
  const abstract = sheet.abstracts.find(item=>item.id===instance.abstractId);
  const override = instance.overrides.find(item=>item.index===index);
  return {
    partPath:sheet.partPath, abstractId:instance.abstractId, linkedNumberingId:instance.linkedNumberingId,
    numberingStyleLink:abstract?.numberingStyleLink,
    base:level(abstract?.levels.find(item=>item.index===index)),
    override:override && {start:override.startOverride, level:level(override.level)},
    effective:level(fieldsOf(paragraph.numberingDefinition)),
  };
}

function isParagraph(block: Block): block is Paragraph {
  return block.type === 'paragraph';
}

function isTable(block: Block): block is Table {
  return block.type === 'table';
}

function *walkBlock(block: Block, location: Location): Generator<LocatedNode, void, void> {
  if (isParagraph(block)) yield { kind: 'paragraph', node: block, location };
  if (!isTable(block)) return;
  yield { kind: 'table', node: block, location };
  for (const row of block.rows) for (const cell of row.cells) {
    const nested = { ...location, tablePath:[...(location.tablePath??[]),block.id], tableId: block.id, rowId: row.id, cellId: cell.id };
    yield { kind: 'cell', node: cell, location: nested, table: block };
    for (const child of cell.blocks) yield* walkBlock(child, nested);
  }
}

function sectionEnd(word: DocxReadAst['word'], index: number): number {
  return index === word.sections.length - 1 ? word.blocks.length : itemAt(word.sections, index).endBlockIndex;
}

function *walkBody(word: DocxReadAst['word']): Generator<LocatedNode, void, void> {
  let sectionIndex = 0;
  for (const [index, block] of word.blocks.entries()) {
    while (sectionIndex < word.sections.length - 1 && index >= sectionEnd(word, sectionIndex)) sectionIndex++;
    yield* walkBlock(block, { ...optionalField('sectionId', word.sections[sectionIndex]?.id) });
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
    length: block.text.length, styleId: block.styleId, outlineLevel: block.outlineLevel,
    parentContentControlId:block.parentContentControlId };
  if (isTable(block)) return { type: block.type, id: block.id, caption: brief(block.caption),
    ...(block.parentContentControlId ? { parentContentControlId:block.parentContentControlId } : {}),
    rowCount: block.rows.length, columnCount: block.columnWidths.length };
  return { type: block.type, id: block.id ?? block.drawingId, preview: brief(block.text),
    drawingId:block.drawingId, anchorParagraphId:block.anchorParagraphId };
}

function summarizeSection(section: Section, endBlockIndex: number) {
  const stories = (items: readonly Story[] = []) => items.map(story => ({
    type: story.type, partPath: story.partPath, inherited: story.inherited === true,
    paragraphCount: story.textParagraphs?.length ?? 0,
    preview: brief(story.textParagraphs?.[0]?.[0]),
    ...(story.watermarks?.length ? {
      watermarkCount:story.watermarks.length,
      watermarks:story.watermarks.slice(0,8).map(mark => ({
        ...pickProperties(mark,['width','height','rotation','opacity','color','fontSize','bold','italic']),
        text:brief(mark.text),
      })),
    } : {}),
  }));
  return {
    id: section.id, startBlockIndex: section.startBlockIndex, endBlockIndex,
    pageLayout: pickProperties(section.pageLayout, ['width', 'height', 'orientation', 'margins', 'gutter', 'sectionStart', 'pageNumberStart', 'pageNumberFormat', 'pageChapterStyle', 'pageChapterSeparator', 'verticalAlignment', 'headerDistance', 'footerDistance',
      'columns','lineNumbering','pageBorders','textDirection']),
    differentFirstPage: section.differentFirstPage === true, headers: stories(section.headers), footers: stories(section.footers),
  };
}

function arrayPage<T, V>(items: readonly T[], offset: number, limit: number, summarize: (item: T, index: number) => V) {
  const end = Math.min(offset + limit, items.length);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined,
    items: items.slice(offset, end).map((item, index) => summarize(item, offset + index)) };
}

function scanPage<T>(found: Iterable<T, void, void>, offset: number, limit: number) {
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
    if (entry.kind !== 'paragraph' || entry.node.outlineLevel === undefined ||
      entry.node.outlineLevel < 0 || entry.node.outlineLevel >= 9 || !entry.node.text.trim()) continue;
    yield { ...summarizeBlock(entry.node), ...entry.location,
      ...(entry.node.listMarker ? {listMarker:pickProperties(fieldsOf(entry.node.listMarker),['kind','text','chapterNumber'])} : {}) };
  }
}

// A positive result must be usable with word.replaceFoundRanges. Controls,
// restricted stories and structured runs require their own editing routes.
function textRestriction(node:Paragraph, word:DocxReadAst['word'], reviewMode:unknown, permitted=false) {
  if (reviewMode === 'original' || reviewMode === 'final') return 'review-view';
  const protection = word.settings?.documentProtection;
  if (!permitted && protection?.enforcement && protection.edit !== 'none') return 'document-protected';
  if (node.parentContentControlId || node.runs.some(run => run.contentControl)) return 'content-control';
  if (node.reviewContainers || node.reviewMarkers ||
    node.runs.some(run => run.revision || run.href || run.fieldId || run.image || run.math || run.equation || run.noteReference))
    return 'structured-paragraph';
  return undefined;
}

function firstEditablePosition(word:DocxReadAst['word'], reviewMode:unknown, signal?:Pick<AbortSignal,'throwIfAborted'>) {
  for (const entry of walkBody(word)) {
    signal?.throwIfAborted();
    if (entry.kind === 'paragraph' && !textRestriction(entry.node,word,reviewMode))
      return { storyId:'word:story:body', ...entry.location, paragraphId:entry.node.id, offset:0, offsetUnit:'utf-16' };
  }
  return undefined;
}

function *matches(nodes: Iterable<LocatedNode, void, void>, word:DocxReadAst['word'], request: Fields, signal?: Pick<AbortSignal,'throwIfAborted'>) {
  const permissions=wordReadOnlyPermission(word);
  const exactWidth = request.exactWidth !== false;
  if (typeof request.query !== 'string') throw new TypeError('Word 搜索需要 query');
  const literal = literalWordSearch(request.query, request.matchCase === true, exactWidth);
  for (const entry of nodes) {
    signal?.throwIfAborted();
    if (entry.kind !== 'paragraph') continue;
    const { id, text } = entry.node;
    for (const {start:startOffset,end:endOffset} of wordSearchRanges(text,literal,{exactWidth},signal)) {
      const value = text.slice(startOffset,endOffset);
      const { tableId, rowId, cellId, storyId = 'word:story:body' } = entry.location;
      const before = Math.max(0, startOffset - 40), after = Math.min(text.length, endOffset + 40);
      const restriction = storyId !== 'word:story:body' ? 'story'
        : textRestriction(entry.node,word,request.reviewMode,permissions?.allows(id,startOffset,endOffset)) ?? (word.trackChanges ? 'track-changes' : undefined);
      yield { paragraphId: id, storyId, ...entry.location, startOffset, endOffset, text: value,
        offsetUnit:'utf-16', expectedText:value, editableBoundary:true,
        replacementCandidate: !restriction, ...(restriction ? { restriction } : {}),
        target: { kind: 'paragraph', storyId, tableId, rowId, cellId },
        prefix: text.slice(before + Number(splitsCharacter(text, before)), startOffset),
        suffix: text.slice(endOffset, after - Number(splitsCharacter(text, after))) };
    }
  }
}

// A compact reading is sufficient here. Do not expose nested run properties
// or include the entire annotation tree in every paragraph slice.
function rubySummary(ruby:import('./wordModel.js').Ruby){
  let annotation='';
  for(const run of ruby.annotationRuns){
    if(typeof run.text==='string')annotation+=run.text.slice(0,513-annotation.length);
    if(annotation.length>512)break;
  }
  return {...pickProperties(ruby,['alignment','language','fontSize','raise','baseFontSize']),
    annotation:annotation.length<=512?annotation:annotation.slice(0,graphemePageEnd(annotation,0,512))+'…'};
}

function readParagraph(paragraph: Paragraph, offset: number, limit: number, explain=false) {
  const { text } = paragraph;
  if (offset > text.length || !graphemeBoundary(text,offset)) {
    throw new RangeError('Word 段落读取偏移超出范围或位于字符中间');
  }
  let endOffset = graphemePageEnd(text,offset,offset+limit);
  type RunSummary = Pick<Run,'text'> & Partial<Pick<Run,
    typeof textProperties[number] | 'directFormat' | 'fontReferences' | 'noteReference' | 'break' | 'symbol' | 'revision'>> & {
    runIndex?: number; startOffset: number; endOffset: number; drawingId?: string; ruby?: ReturnType<typeof rubySummary>;
    formatSources?: ReturnType<typeof wordFormatSources> };
  const runs: RunSummary[] = [];
  const objects: { offset: number; runIndex: number; kind: 'drawing' | 'note' | 'field' | 'equation' |
    'lastRenderedPageBreak'; drawingId?: string; resourceId?: DocxAgentDrawing['resourceId'];
    noteReference?: Run['noteReference']; fieldId?: Run['fieldId'] }[] = [];
  let cursor = 0;
  let objectsTruncated = false;
  for (const [index,run] of paragraph.runs.entries()) {
    const start = cursor;
    cursor += run.text.length;
    if (!run.text.length && start>=offset && (start<endOffset || start===endOffset && endOffset===text.length)
      && (run.image || run.noteReference || run.math || run.equation || run.fieldId)) {
      if(objects.length<64) objects.push({ offset:start, runIndex:index, ...optionalField('drawingId', run.image?.drawingId),
        resourceId:run.image?.resourceId, noteReference:run.noteReference, fieldId:run.fieldId,
        kind:run.image?'drawing':run.noteReference?'note':run.fieldId?'field':'equation' });
      else objectsTruncated = true;
    }
    if (run.lastRenderedPageBreak && start>=offset && (start<endOffset || start===endOffset && endOffset===text.length)) {
      if (objects.length<64) objects.push({offset:start,runIndex:index,kind:'lastRenderedPageBreak'});
      else objectsTruncated=true;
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
      ...(explain?{runIndex:index}:{}), startOffset: from, endOffset: to, text: text.slice(from, to),
      ...pickProperties(run, textProperties), directFormat: run.directFormat,
      ...(run.break?{break:run.break}:{}),...(run.symbol?{symbol:run.symbol}:{}),
      ...(run.ruby?{ruby:rubySummary(run.ruby)}:{}),
      formatSources: wordFormatSources(paragraph, run, textProperties),
      fontReferences: run.fontReferences, language: run.language, fieldId: run.fieldId,
      ...optionalField('drawingId', run.image?.drawingId), noteReference: run.noteReference, ...optionalField('revision', run.revision && { ...optionalField('id', run.revision.id), ...optionalField('type', run.revision.type) }),
    });
  }
  return {
    ...pickProperties(paragraph, ['paraId','textId']),
    type: paragraph.type, id: paragraph.id, styleId: paragraph.styleId, outlineLevel: paragraph.outlineLevel,
    interval: 'half-open', length: text.length, startOffset: offset, endOffset, text: text.slice(offset, endOffset),
    nextOffset: endOffset < text.length ? endOffset : undefined, runs,
    ...(objects.length ? {objects:objects.filter(obj=>obj.offset<endOffset || endOffset===text.length),objectsTruncated} : {}),
    offsetUnit: 'utf-16', directParagraphFormat: paragraph.directParagraphFormat,
    drawingId: paragraph.drawingId, ordinal: paragraph.ordinal, parentContentControlId: paragraph.parentContentControlId,
    ...(paragraph.numberingId!==undefined?{numberingId:paragraph.numberingId,numberingLevel:paragraph.numberingLevel,
      listMarker:pickProperties(fieldsOf(paragraph.listMarker),['kind','text','numberFormat','customNumberFormat','referenceNumbers','chapterNumber'])}:{}),
    paragraphFormat: pickProperties(paragraph.paragraphFormat, paragraphProperties),
    ...optionalField('formatSources', wordFormatSources(paragraph, undefined, paragraphProperties)),
  };
}

function readTable(table: Table, offset: number, limit: number, column?: number, explain=false) {
  const {slots,problems} = wordLogicalGrid(table);
  return {
    ...(problems.length ? { gridIssues:problems.slice(0,100), gridIssueCount:problems.length } : {}),
    // Keep grid and formatting data on the targeted read. Body summaries
    // and each of the many cell thumbnails stay independent of table width.
    table: {
      ...summarizeBlock(table),
      ...(explain ? pickProperties(table,['lookDeclaration','lookSource']) : {}),
      ...pickProperties(table,['styleId','width','layout','indent','alignment','look','borders',
        'cellMargins','cellSpacing','floatingPosition','rowBandSize','columnBandSize']),
      ...(column === undefined ? {
        columnWidths: table.columnWidths.slice(0,256),
        ...(table.columnWidths.length>256?{columnWidthsTruncated:true}:{}),
      } : {column,columnWidth:table.columnWidths[column-1]}),
    },
    ...arrayPage(table.rows, offset, limit, (row, index) => ({
      ...pickProperties(row,['paraId','textId']),
      ...(row.parentContentControlId ? { parentContentControlId:row.parentContentControlId } : {}),
      id: row.id, row: index + 1, repeatHeader:row.repeatHeader===true, gridBefore: row.gridBefore, gridAfter: row.gridAfter,
      ...pickProperties(row,['height','heightRule','cantSplit']),
      ...(explain ? pickProperties(row,['rowExceptionProperties','conditionalRegion']) : {}),
      cells: row.cells.filter(cell => column === undefined
        || column > cell.gridColumnIndex && column <= cell.gridColumnIndex + (cell.colSpan ?? 1))
        .map(cell => ({
          ...(cell.parentContentControlId ? { parentContentControlId:cell.parentContentControlId } : {}),
          ...(explain ? pickProperties(cell,['shading','styleTrace','conditionalRegion']) : {}),
          id: cell.id, column: cell.gridColumnIndex + 1, colSpan: cell.colSpan, verticalMerge: cell.verticalMerge,
          masterCellId: slots.get(cell.id)?.masterCellId, rowSpan: slots.get(cell.id)?.rowSpan,
          paragraphIds:cell.blocks.filter(isParagraph).slice(0,32).map(p=>p.id),
          nestedTableIds:cell.blocks.filter(isTable).slice(0,32).map(t=>t.id),
          blockCount: cell.blocks.length, firstBlock: cell.blocks[0] && summarizeBlock(cell.blocks[0]),
        })),
    })),
  };
}

function contentsOverview(word:DocxReadAst['word'],offset:number,limit:number) {
  const tables=[...word.contentsTables??[],...word.manualContents??[]];
  return tables.length?{contents:arrayPage(tables,offset,limit,t=>({
    id:t.id,startParagraphId:t.startParagraphId,paragraphCount:t.paragraphIds.length,
    page:!!t.page,manual:'manual' in t && !!t.manual,locked:!!t.locked,
  }))}:{};
}

const otherScopes = new Set(['stories', 'bookmarks', 'drawings', 'equations', 'revisions', 'resources', 'fonts']);
type StoryIndex = { list: ReturnType<typeof wordStories>; blocks: Map<string, Block[]> };
const indexes = new WeakMap<DocxReadAst, StoryIndex>();
function storyIndex(ast: DocxReadAst): StoryIndex {
  let value = indexes.get(ast);
  if (value) return value;
  const blocks = new Map<string,Block[]>();
  const list = wordStories(ast.word, ast.container, blocks);
  value = { list, blocks };
  indexes.set(ast, value);
  return value;
}

function *walkSelected(ast: DocxReadAst, storyId?: string, access?:DocxReadAccess): Generator<LocatedNode, void, void> {
  if (!storyId) return yield* walkBody(ast.word);
  const { list, blocks } = storyIndex(ast);
  if (storyId !== '*' && !blocks.has(storyId)) throw new Error('Word 文本区域不存在');
  for (const story of list) {
    if (storyId !== '*' && storyId !== story.id) continue;
    if (access && !(story.kind==='body' && access.scopes.includes('body') ||
      story.kind==='comment' && access.scopes.includes('comments'))) continue;
    const loc = { storyId: story.id, storyKind: story.kind, partPath: story.partPath };
    if (story.kind === 'body') {
      for (const entry of walkBody(ast.word)) yield { ...entry, location: { ...entry.location, ...loc } };
    } else {
      for (const block of blocks.get(story.id) ?? []) yield* walkBlock(block, loc);
    }
  }
}

// Index only the requested story. The index belongs to a single immutable
// snapshot. A revision with new blocks cannot hit an old table or cell.
type Lookup = Map<string,LocatedNode | null>;
// Header/footer blocks can be shared across many immutable body edits. Their
// lookup locations depend on the part and story ID, never on the body version.
const addresses = new WeakMap<object,Map<string,Lookup>>();
function lookup(ast:DocxReadAst, storyId:string | undefined, kind:string, normalized:string, signal?:Pick<AbortSignal,'throwIfAborted'>) {
  const storyKey = storyId ?? '';
  const parts = storyId && /^word:story:(header|footer):/u.test(storyId) ? storyIndex(ast).blocks.get(storyId) : undefined;
  const owner = parts && Object.isFrozen(parts) ? parts : ast;
  const byStory = addresses.get(owner) ?? new Map<string,Lookup>();
  let nodes = byStory.get(storyKey);
  if (!nodes) {
    nodes = new Map<string, LocatedNode | null>();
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
  const box=fieldsOf(object.box);
  const diagram=fieldsOf(object.diagram);
  const anchor=fieldsOf(object.anchor), group=fieldsOf(object.group);
  const commands: Record<string, string[]> = {
    image: ['word.setImageProperties','word.replaceImage'],
    chart: ['word.updateChart'], diagram: ['word.updateDiagram',...(diagram?.cachedDrawing?['word.refreshDiagramDrawing']:[]),
      ...(diagram?.canAppendNode||diagram?.hierarchy?['word.insertDiagramNode']:[]),
      ...(diagram?.hierarchy?['word.changeDiagramLevel','word.deleteDiagramNode']:[])],
    ink: ['word.updateInk'],
    model3d: object.drawingExtensions && !anchor?.locked ? ['word.setImageProperties'] : [],
    'text-box': ['word.updateDrawing', ...(box?.simple ? ['word.setTextBoxText'] : []),
      ...(box?.editable ? ['word.editTextBoxParagraph'] : []),
      ...(box && !box.wordArtPreset && !box.continuation ? ['word.setTextBoxDirection','word.linkTextBoxes'] : [])],
    'word-canvas': anchor?.locked ? [] : ['word.insertShape','word.setImageProperties','word.transformGroupMembers'],
    'shape-group': group?.gvml
      ? (object.drawingExtensions && !anchor?.locked?['word.setImageProperties']:[])
      : group?.kind==='shape-group'
      ? ['word.transformGroupMembers',...(object.placement==='floating'?['word.ungroupShapes']:[])] : [],
    shape: object.shapeVisibility || object.geometryDetail ? ['word.updateDrawing','word.setImageProperties'] : ['word.updateDrawing'],
    equation: ['word.editMathSlot', ...(typeof object.linear === 'string' ? ['word.writeMathLinear'] : [])],
    'embedded-object': [...(object.previewResourceId ? ['word.setEmbeddedObjectPreview'] : []),
      ...(object.attachmentName?['word.replaceFileAttachment']:[])],
  };
  const editable = location.storyKind === 'body' && (equation || !!object.drawingId)
    || kind === 'image' && !!object.drawingId && object.inParagraph === true
      && ['header','footer','comment','footnote','endnote','text-box'].includes(location.storyKind ?? '');
  const operations = editable ? commands[kind] ?? [] : [];
  const access = (kind === 'embedded-object' && !object.attachmentName) || kind === 'retained' ? 'preserve'
    : operations.length ? 'editable' : 'read-only';
  return { ...object, ...location, objectKind:kind, access, operations,
    ...(object.partPath ? { objectPartPath:object.partPath } : {}),
    ...(kind === 'embedded-object' ? { previewOnly: !object.attachmentName } : {}) };
}

function *separateDrawings(blocks: readonly Block[], location: Location): Generator<Fields, void, void> {
  for (const block of blocks) {
    if (isTable(block)) {
      for (const row of block.rows) for (const cell of row.cells) {
        yield* separateDrawings(cell.blocks, { ...location, tableId:block.id, rowId:row.id, cellId:cell.id });
      }
    } else if (block.type === 'drawing' || block.type === 'image') {
      const object: Fields = block;
      if (object.inParagraph) continue;
      yield { ...describeObject(object,location,false), id: object.drawingId ?? object.id,
        paragraphId:object.anchorParagraphId };
    }
  }
}

function readAdditional(ast: DocxReadAst, scope: string, id: string | undefined, offset: number, limit: number, storyId?: string) {
  if (scope === 'stories') {
    const { list, blocks } = storyIndex(ast);
    if (!id) return arrayPage(list, offset, limit, ({ blockIds, ...story }) => ({ ...story, blockCount: blockIds.length }));
    const story = list.find(s => s.id === id);
    if (!story) throw new Error('Word 文本区域不存在');
    const { blockIds, ...info } = story;
    return { story: info, ...arrayPage(blocks.get(id) ?? [], offset, limit, summarizeBlock) };
  }
  const word = ast.word;
  const items: Fields[] = [];
  if (scope === 'resources') {
    const preview = ast.preview;
    for (const [path, resource] of Object.entries(preview.resources)) items.push({ ...resource, id: resource.id ?? path, path });
  } else if (scope === 'revisions') {
    const ownership = new Map<string,Fields[]>();
    const add = (owner:Table | Row | Cell,location:Fields) => {
      for (const marker of owner.reviewMarkers??[]) {
        const key = marker.type + '/' + marker.id;
        const locations = ownership.get(key) ?? [];
        locations.push(location);
        ownership.set(key,locations);
      }
    };
    for (const entry of walkBody(ast.word)) {
      if (entry.kind==='paragraph') {
        let offset=0;
        for (const run of entry.node.runs) {
          if (run.revision) {
            const key=run.revision.type+'/'+run.revision.id;
            const locations=ownership.get(key)??[];
            locations.push({...entry.location,paragraphId:entry.node.id,startOffset:offset,
              endOffset:offset+run.text.length,offsetUnit:'utf-16'});
            ownership.set(key,locations);
          }
          offset+=run.text.length;
        }
        continue;
      }
      if (entry.kind !== 'table') continue;
      const tableId = entry.node.id;
      add(entry.node,{tableId});
      for (const row of entry.node.rows) {
        const rowId = row.id;
        add(row,{tableId,rowId});
        for (const cell of row.cells) add(cell,{tableId,rowId,cellId:cell.id});
      }
    }
    // Keep every native marker addressable, but use the same logical
    // identity as the review pane for a move and its paired endpoint.
    const owners=new Map<string,string>();
    for(const entry of wordLogicalRevisions(word.revisions ?? [])){
      for(const member of wordRevisionMembers(entry)) {
        if (typeof member.id==='string' && typeof entry.id==='string') owners.set(member.id,entry.id);
      }
    }
    for (const revision of word.revisions ?? []) {
      const locations = ownership.get(revision.type + '/' + revision.id);
      items.push({...revision,logicalId:owners.get(revision.id) ?? (revision.type==='move-to' && revision.pairedRevisionId || revision.id),...(locations?{locations}:{})});
    }
  } else if (scope === 'drawings' || scope === 'equations') {
    for (const entry of walkSelected(ast, storyId ?? '*')) {
      if (entry.kind !== 'paragraph') continue;
      let cursor = 0;
      for (const [index, run] of entry.node.runs.entries()) {
        const detail = fieldsOf(scope === 'drawings' ? run.image : run.math ?? run.equation);
        if (detail) items.push({ ...describeObject(detail,entry.location,scope === 'equations'),
          id:detail.drawingId ?? detail.id ?? entry.node.id + ':' + index,
          paragraphId:entry.node.id, startOffset:cursor, endOffset:cursor+run.text.length });
        cursor += run.text.length;
      }
    }
    if (scope === 'drawings') {
      const {list,blocks} = storyIndex(ast);
      for (const story of list) {
        if (storyId && story.id !== storyId) continue;
        for (const item of separateDrawings(blocks.get(story.id) ?? [], {
          storyId:story.id, storyKind:story.kind, partPath:story.partPath,
        })) items.push(item);
      }
    }
  } else {
    if (scope==='bookmarks') for (const item of word.bookmarks) items.push({...item});
    if (scope==='fonts') for (const [i,item] of word.fonts.entries()) {
      items.push({...item,id:String(('id' in item ? item.id : undefined) ?? item.name ?? i)});
    }
  }
  if (id) {
    const selected = items.filter(item => String(item.id) === id);
    if (selected.length !== 1) throw new Error('Word 对象已失效或标识不唯一');
    const item=itemAt(selected, 0);
    const group=fieldsOf(item.group);
    if(scope==='drawings' && group && isList(group.drawingOptions)) {
      return { item:{...item,group:{...group,drawingOptions:arrayPage(group.drawingOptions,offset,limit,value=>value)}} };
    }
    return { item };
  }
  if (scope==='fonts') {
    const {themeFonts,fontTable,partDiagnostics,themePalette}=ast.word;
    const options=themePalette?.drawingOptions;
    const themeOptions=options?arrayPage(options,offset,limit,item=>item):undefined;
    const diagnostics=partDiagnostics?.filter(d=>d.role==='fontTable'||d.role==='font')??[];
    return {themeFonts,fontTable,...(themeOptions?{themeOptions}:{}),...(diagnostics.length?{diagnostics}:{}),...arrayPage(items,offset,limit,item=>({
      id:item.id,name:item.name,alternateName:item.alternateName,
      embeddingCount:isList(item.embeddings)?item.embeddings.length:0,
    }))};
  }
  return arrayPage(items, offset, limit, item => pickProperties(item, ['id', 'name', 'type', 'mimeType', 'path', 'text', 'placement',
    'partPath', 'storyId', 'paragraphId', 'startParagraphId', 'endParagraphId', 'startOffset', 'endOffset', 'columns', 'columnIssue', 'shadowedBy', 'drawingKind', 'resourceId',
    'author','date','logicalId','pairedRevisionId','moveName','locations','objectPartPath','objectKind','operations',
    'access','width','height','previewOnly','objectResourceId','previewResourceId','relationshipId','graphicUri']));
}

const styleHashes = new WeakMap<object, string>();
const digests = new WeakMap<DocxReadAst, Fields>();
function digest(ast: DocxReadAst,signal?:Pick<AbortSignal,'throwIfAborted'>) {
  const prior = digests.get(ast);
  if (prior) return prior;
  const paragraphs: [string | undefined, string][] = [];
  const formatting: [Paragraph['styleId'], Paragraph['paragraphFormat'],
    [number, Fields, Run['directFormat'], Run['fontReferences'], Run['language']][]][] = [];
  const structure: [string | undefined, string, boolean, boolean, (number | string | undefined)[] | undefined][] = [];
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
    (name, item: unknown) => ['meta','sourceSpan'].includes(name) ? undefined : item));
  const { styleSheet, ...word } = ast.word;
  let styleHash = '';
  if (styleSheet && typeof styleSheet === 'object') {
    styleHash = styleHashes.get(styleSheet) ?? hash(styleSheet);
    styleHashes.set(styleSheet, styleHash);
  }
  const result = Object.freeze({ algorithm: 'SHA-256', text: hash(paragraphs), paragraphCount: paragraphs.length,
    formatting: hash([formatting, styleHash]), semantic: hash([word, styleHash]),
    structure:hash(structure), relationships:hash(ast.container.relationshipSets), preserved:preservationDigest(ast,signal) });
  digests.set(ast, result);
  return result;
}

function readSelection(ast: DocxReadAst, request: Fields, scope: typeof scopes[number], snapshotKey?: string, signal?: Pick<AbortSignal,'throwIfAborted'>,access?:DocxReadAccess): Fields {
  const { word } = ast;
  const { id, query, storyId } = request;
  const viewId=typeof request.viewId === 'string' ? request.viewId : undefined;
  if (storyId !== undefined && (typeof storyId !== 'string' || !storyId.trim() || !['search','paragraph','cell','table','drawings'].includes(scope)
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
  const limit = boundedInteger(request.limit, 'limit', 1, scope === 'paragraph' || request.commentText ? wordReadSelectorSchema.properties.limit.maximum : 100,
    scope === 'paragraph' || request.commentText ? 1600 : scope === 'table' ? 6 : 24);
  if (scope==='fields' && request.page!==undefined) {
    const physical=boundedInteger(request.page,'page',1,Number.MAX_SAFE_INTEGER,1);
    return readDocxPageFields(ast,currentDocxLayout(ast,snapshotKey,viewId),physical,id,offset,limit);
  }
  if (scope !== 'page' && request.page !== undefined) throw new TypeError('page 只用于纸面页码查询');
  if (request.plotIndex !== undefined || request.seriesIndex !== undefined) {
    if (objectScope !== 'charts' || typeof id !== 'string' || request.plotIndex === undefined || request.seriesIndex === undefined) {
      throw new TypeError('plotIndex 和 seriesIndex 仅用于指定图表 id 的 charts 查询，请同时填写');
    }
    return readDocxAgentObjects(word, objectScope, id, offset, limit, {
      plotIndex: boundedInteger(request.plotIndex, 'plotIndex', 0, Number.MAX_SAFE_INTEGER, 0),
      seriesIndex: boundedInteger(request.seriesIndex, 'seriesIndex', 0, Number.MAX_SAFE_INTEGER, 0),
    });
  }
  if (scope === 'digest') {
    const layout = snapshotKey && matchingDocxLayout(ast,snapshotKey,viewId);
    return {...digest(ast,signal), ...(layout ? { layout:layout.fingerprint } : {})};
  }
  if (scope === 'readingOrder') return { offsetUnit:'utf-16',
    ...scanPage(docxReadingOrder(word,signal),offset,limit) };
  if (scope === 'page' || scope === 'selection') return readDocxLayout(ast, currentDocxLayout(ast, snapshotKey,viewId), scope,
    boundedInteger(request.page, 'page', 1, Number.MAX_SAFE_INTEGER, 1), offset, limit,!!access);
  if (otherScopes.has(scope)) return readAdditional(ast, scope, id, offset, limit, storyId);
  if (scope === 'package' && request.dependencies) return packageDependencies(ast,offset,limit,signal);
  if (scope === 'package') return readDocxPackageView(ast, id, offset, limit);
  if (scope==='comments' && request.commentText) {
    const comment=word.comments?.find(item=>item.id===id);
    if (!comment) throw new Error('当前 Word AST 中没有指定的批注节点');
    const text=String(comment.text??'');
    if (offset>text.length||!graphemeBoundary(text,offset)) throw new RangeError('批注偏移不在字素边界上');
    const endOffset=graphemePageEnd(text,offset,offset+limit);
    return {id,length:text.length,offsetUnit:'utf-16',startOffset:offset,endOffset,text:text.slice(offset,endOffset),
      nextOffset:endOffset<text.length?endOffset:undefined};
  }
  if (objectScope) return readDocxAgentObjects(word, objectScope, id, offset, limit);
  if (scope === 'overview') return {
    ...pickProperties(fieldsOf(word),['pageBackground','pageBackgroundTheme','pageBackgroundGradient','pageBackgroundImage']),
    ...(word.themePalette ? {themePalette:pickProperties(fieldsOf(word.themePalette),['colorName','fontName','palette','mappings','formats','family','obsoleteId'])}:{}),
    ...contentsOverview(word,offset,limit),
    firstEditablePosition:firstEditablePosition(word,request.reviewMode,signal),
    blockCount: word.blocks.length, trackChanges: word.trackChanges === true, revisionCount: word.revisions?.length ?? 0,
    ...(word.editableRanges?.length ? {
      editableRangeCount: word.editableRanges.length,
      editableRanges: word.editableRanges.slice(0,64).map(range=>({
        ...pickProperties(range,['id','group','start','end','colFirst','colLast']), editor:brief(range.editor,255),
      })),
    } : {}),
    logicalRevisionCount: wordLogicalRevisions(word.revisions ?? []).length,
    ...arrayPage(word.sections, offset, limit, (section, index) => summarizeSection(access?{...section,headers:[],footers:[]}:section, sectionEnd(word, index))),
  };
  if (scope === 'body') return arrayPage(word.blocks, offset, limit, summarizeBlock);
  if (scope === 'outline') return scanPage(headings(word), offset, limit);
  if (scope === 'search') return scanPage(matches(walkSelected(ast, storyId,access), word, request,signal), offset, limit);
  if (typeof id !== 'string') throw new TypeError('Word 读取需要节点 id');
  const normalized = id.toLowerCase();
  if (scope === 'section') {
    const index = word.sections.findIndex(section => section.id.toLowerCase() === normalized);
    const section = word.sections[index];
    if (!section) throw new Error(`当前 Word AST 中没有分节节点 ${id}`);
    const end = sectionEnd(word, index);
    return { section: summarizeSection(access?{...section,headers:[],footers:[]}:section, end),
      ...arrayPage(word.blocks.slice(section.startBlockIndex, end), offset, limit, summarizeBlock) };
  }
  const entry = lookup(ast,storyId,scope,normalized,signal);
  if (entry) {
    if (entry.kind === 'paragraph') {
      const slice=readParagraph(entry.node,offset,limit,!!request.explainFormat);
      if(!request.explainFormat)return {...entry.location,...slice};
      const styles=word.styleSheet?.styles??[];
      const path=(id:unknown)=>{
        const seen=new Set<string>();
        const chain: { id: string; name: string; basedOn: string | undefined }[]=[];
        while(typeof id==='string' && id){
          if(seen.has(id))return {chain,unresolved:'cycle',id};
          seen.add(id);
          const style=styles.find(s=>s.id===id);
          if(!style)return {chain,unresolved:'missing',id};
          chain.push({id:style.id,name:style.name,basedOn:style.basedOn});
          id=style.basedOn;
        }
        return {chain};
      };
      const common:Fields={},mixed:string[]=[];
      for(const key of textProperties) {
        const values=new Set(slice.runs.map(run=>run[key]));
        if(values.size>1)mixed.push(key);
        else if(!values.has(undefined) && values.size)common[key]=values.values().next().value;
      }
      const characters=Array.from(new Set(slice.runs.map(run=>run.styleId).filter(Boolean)),path);
      const owners=wordFormatOwners(entry.node,entry.location.partPath??ast.container.documentPart,word.styleSheet,slice);
      return {...entry.location,...slice,format:{paragraph:path(entry.node.styleId),characters,common,mixed,owners,
        numbering:listSources(word.numbering,entry.node)}};
    }
    if (entry.kind === 'cell') {
      const grid=wordLogicalGrid(entry.table);
      const slot=grid.slots.get(entry.node.id);
      const issues=grid.problems.filter(problem=>problem.cellId===entry.node.id);
      return { ...entry.location, ...slot, verticalMerge:entry.node.verticalMerge,
        ...(request.explainFormat ? pickProperties(entry.node,['styleTrace','conditionalRegion','inheritedCellProperties','directCellProperties']) : {}),
        ...pickProperties(entry.node,['width','verticalAlign','textDirection','margins','shading','borders',
          'tableStyleBorders','noWrap','fitText']),
        ...(entry.node.parentContentControlId ? { parentContentControlId:entry.node.parentContentControlId } : {}),
        ...(issues.length ? {gridIssues:issues} : {}),
        ...arrayPage(entry.node.blocks, offset, limit, summarizeBlock) };
    }
    return { ...entry.location, depth:(entry.location.tablePath?.length??0)+1, ...readTable(entry.node, offset, limit, request.column === undefined
      ? undefined : boundedInteger(request.column, 'column', 1, entry.node.columnWidths.length, 1),request.explainFormat===true) };
  }
  throw new Error(`当前 Word AST 中没有 ${scope} 节点 ${id}`);
}

// Keep the blocks/sections shape used by older callers while bounding the
// initial read. Every continuation is a regular, revision-bound AST query.
export function readDocxAgentOverview(ast:DocxReadAst, snapshotKey?:string, signal?:Pick<AbortSignal,'throwIfAborted'>, access?:DocxReadAccess) {
  return docxRead('default', () => {
    assertDocxProjection(ast);
    return overviewFromAst(ast, snapshotKey, signal,access);
  });
}

function overviewFromAst(ast:DocxReadAst, snapshotKey?:string, signal?:Pick<AbortSignal,'throwIfAborted'>,access?:DocxReadAccess) {
  const read = (scope:string):Fields => readDocxAgentView(ast,{scope},snapshotKey,signal,access).word;
  const overview = read('overview'), outline = read('outline'), body = read('body');
  let truncated = [overview,outline,body].some(page => page.nextOffset !== undefined);
  if (!isList(body.items)) throw new TypeError('Invalid DOCX body items');
  const blocks = ast.word.blocks.slice(0,body.items.length).map(block => {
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
    if ("text" in block && block.text && block.text.length>160) truncated = true;
    return summarizeBlock(block);
  });
  return {kind:'office',format:'docx',officeKind:'word',word:{
    ...overview, sections:overview.items, blocks, outline:outline.items,
    partial:true, truncated, trackChanges:ast.word.trackChanges === true,
    continuation:{sections:overview.nextCursor, outline:outline.nextCursor, body:body.nextCursor},
  }};
}

export function readDocxAgentView(ast: DocxReadAst, selector: unknown, snapshotKey?: string, signal?:Pick<AbortSignal,'throwIfAborted'>,access?:DocxReadAccess,layoutKey=snapshotKey) {
  signal?.throwIfAborted();
  if (!isObject(selector)) throw new TypeError('Word 读取范围必须是对象');
  const request = { ...selector };
  checkDocxReadScope(access,request);
  for (const key of Object.keys(request)) {
    if (!Object.hasOwn(wordReadSelectorSchema.properties,key))
      throw new TypeError('未知 Word 读取参数 ' + key);
  }
  for (const key of ['matchCase','exactWidth']) {
    if (request[key] !== undefined && (request.scope !== 'search' || typeof request[key] !== 'boolean'))
      throw new TypeError('Word ' + key + ' 仅用于 search 查询，需为布尔值');
  }
  if (request.reviewMode !== undefined && !docxReviewModes.some(mode => mode === request.reviewMode))
    throw new TypeError('Word reviewMode 只允许 ' + docxReviewModes.join('、'));
  if (typeof request.scope !== 'string') throw new TypeError('Word 读取需要指定范围');
  checkDocxReference(request.nodeRef,snapshotKey,request.scope,request.id,request.storyId,request.reviewMode);
  const pageFields=request.scope==='fields' && request.page!==undefined;
  if (request.viewId!==undefined && (typeof request.viewId!=='string' || !request.viewId.trim() ||
      request.viewId.length>512 || !pageFields && !['page','selection','digest'].includes(String(request.scope))))
    throw new Error('Word 视图标识无效');
  const layout = pageFields || request.scope === 'page' || request.scope === 'selection'
    ? currentDocxLayout(ast,layoutKey,request.viewId) : undefined;
  if(request.dependencies!==undefined && (request.scope!=='package'||request.id!==undefined||typeof request.dependencies!=='boolean'))
    throw new TypeError('dependencies 只用于无 id 的 package 查询');
  if(request.commentText!==undefined && (request.scope!=='comments'||typeof request.id!=='string'||typeof request.commentText!=='boolean'))
    throw new TypeError('commentText 仅用于指定 id 的 comments 查询');
  if(request.explainFormat!==undefined && (!['paragraph','table','cell'].includes(String(request.scope))||typeof request.explainFormat!=='boolean'))
    throw new TypeError('explainFormat 只用于 paragraph、table 或 cell 查询');
  const maxBytes=boundedInteger(request.maxBytes,'maxBytes',2048,8388608,0);
  if(request.timeoutMs!==undefined){
    const timeout=boundedInteger(request.timeoutMs,'timeoutMs',1,60000,0);
    const end=performance.now()+timeout,outer=signal;
    signal={throwIfAborted(){
      outer?.throwIfAborted();
      if(performance.now()>=end)throw Object.assign(new Error('Word 读取超时，请缩小读取范围'),{code:'docx-read-timeout',retryable:true});
    }};
  }
  let cellOffset=0;
  const cursorFor = (offset: number,cell=0) => String(offset) + (cell?'.'+cell:'') + '.' + sha256Hex(Buffer.from(JSON.stringify([
    snapshotKey, ...(access?[access.id,access.scopes]:[]), request.scope, request.id, request.storyId, request.reviewMode, request.query, request.matchCase, request.exactWidth, request.column, request.page,
    request.viewId, layout?.fingerprint, request.scope === 'selection' ? layout?.selection : undefined, offset, cell, request.dependencies,request.explainFormat,request.commentText,
    ...(request.plotIndex === undefined ? [] : [request.plotIndex, request.seriesIndex]),
  ])));
  if (request.cursor !== undefined) {
    if (typeof request.cursor !== 'string' || request.cursor.length > wordReadSelectorSchema.properties.cursor.maxLength)
      throw new TypeError('Word cursor 需要至多 96 位的续读令牌');
    const components=request.cursor.split('.');
    const offset = Number(components[0]);
    if(components.length===3)cellOffset=Number(components[1]);
    if (request.offset !== undefined || !snapshotKey || !Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(cellOffset) || cellOffset<0 || cursorFor(offset,cellOffset) !== request.cursor)
      throw new Error('Word 续读位置与当前版本或读取范围不匹配，请重新读取');
    request.offset = offset;
  }
  const scope = scopes.find(value => value === request.scope);
  if (!scope) throw new TypeError('Word 读取范围必须指定有效的 scope，可选 ' + scopes.join('、'));
  docxStage('read-query', scope);
  signal?.throwIfAborted();
  const readSlice = () => docxRead(scope, () => {
    assertDocxProjection(ast);
    return readSelection(ast, request, scope, layoutKey, signal,access);
  });
  signal?.throwIfAborted();
  const render=(result:Fields,nextCell=0)=>{
  const nextOffset = result.nextOffset;
  const ref = (id:string) => snapshotKey && docxNodeReference(snapshotKey, scope, id,
    typeof request.storyId === 'string' ? request.storyId : undefined,
    typeof request.reviewMode === 'string' ? request.reviewMode : undefined);
  const refs = snapshotKey && typeof request.id === 'string' ? {nodeRef:ref(request.id)}
    : snapshotKey && scope === 'resources' && isList(result.items) ? {
      items:result.items.map((item:unknown)=>{
        if (!item||typeof item!=='object'||!('id' in item)||typeof item.id!=='string') throw new Error('Invalid Word resource id');
        return {...item,nodeRef:ref(item.id)};
      }),
    } : {};
  return { kind: 'docx.ast-selection', word: { scope, ...result, ...refs,
    ...(maxBytes?{complete:nextOffset===undefined}:{}),
    ...(snapshotKey && typeof nextOffset === 'number' ? { nextCursor: cursorFor(nextOffset,nextCell) } : {}) } };
  };
  const fits=(v:unknown)=>!maxBytes || Buffer.byteLength(JSON.stringify(v))<=maxBytes;
  const offset=Number(request.offset??0);
  let data=readSlice();
  signal?.throwIfAborted();
  if(cellOffset && scope==='table'){
    const row = isList(data.items) ? data.items[0] : undefined;
    if(!isObject(row) || !isList(row.cells) || row.cells.length<=cellOffset)throw new RangeError('Word 续读网格位置已失效');
    row.cells=row.cells.slice(cellOffset);
    row.cellOffset=cellOffset;
  }
  let output=render(data);
  if(fits(output))return output;
  // Never split a run in the middle of a grapheme or discard cells from
  // an oversized row. A snapshot-bound continuation carries both row and cell.
  if(scope==='paragraph'||request.commentText){
    let limit=Number(data.endOffset)-offset;
    while(limit>1){
      request.limit=limit=Math.floor(limit/2);
      data=readSlice();
      signal?.throwIfAborted();
      output=render(data);
      if(fits(output))return output;
    }
  } else if ((scope === 'fields' || scope === 'controls') && request.id !== undefined) {
    // A single cursor moves through the field references, syntax and dependency
    // lists (or options and members) together. Cutting only the first array
    // would repeat items from the adjacent lists on the continuation.
    let limit = Number(request.limit ?? 24);
    while (limit > 1) {
      request.limit = limit = Math.floor(limit / 2);
      data = readSlice();
      signal?.throwIfAborted();
      output = render(data);
      if (fits(output)) return output;
    }
  } else if(isList(data.items)) {
    while(data.items.length>1){
      data.items.length=Math.floor(data.items.length/2);
      data.nextOffset=offset+data.items.length;
      signal?.throwIfAborted();
      output=render(data);
      if(fits(output))return output;
    }
    const row:unknown=data.items[0];
    const cells=scope==='table' && row && typeof row==='object' && 'cells' in row && isList(row.cells) ? row.cells : undefined;
    while(cells && cells.length>1){
      cells.length=Math.floor(cells.length/2);
      data.nextOffset=offset;
      output=render(data,cellOffset+cells.length);
      if(fits(output))return output;
    }
  }
  throw Object.assign(new RangeError('Word 单条结果超出 maxBytes，请增大上限或缩小查询范围'),
    {code:'docx-read-budget',retryable:true});
}
