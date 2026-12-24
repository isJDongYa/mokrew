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
import { optionalField, itemAt, object, isList } from '@mokrew/contracts/field-values';
import type { BibliographySource, WordBibliography } from '../wordBibliography.js';
import { fieldDependencies } from './fieldDependencies.js';

type Fields = Record<string, unknown>;
type ChartSeries = {
  name?: string; categories?: readonly (string|{index:number;value:string})[]; values?: readonly (number|{index:number;value:number})[];
  valueIndexes?: readonly number[]; valuePointCount?: number;
  categoryIndexes?: readonly number[]; categoryPointCount?: number;
  categoryLevels?: readonly (readonly (string|{index:number;value:string|number})[])[];
  xIndexes?: readonly number[]; xPointCount?: number;
  yIndexes?: readonly number[]; yPointCount?: number;
  bubbleSizeIndexes?: readonly number[]; bubbleSizePointCount?: number;
  xValues?: readonly (string|number)[]; yValues?: readonly (string|number)[]; bubbleSizes?: readonly (string|number)[];
};
type PointSelection = { plotIndex: number; seriesIndex: number };
type Chart = { format: string; title?: string; workbook?: Fields; axes?: readonly object[]; options?: readonly Fields[];
  drawingOptions?: readonly Fields[]; extensions?: readonly Fields[];
  userShapes?: { relationshipId:string; partPath?:string; issue?:string; members?:readonly Fields[] };
  plots: readonly ({ type: string; series: readonly ChartSeries[]; filteredSeries?: readonly ChartSeries[] })[] };
type Diagram = {
  definitions?: readonly {part:string; issue?:string; options: readonly Fields[]}[];
  parts?: Fields;
  nodes: readonly { id: string; type: string }[];
  connections: readonly { type: string; sourceId: string; destinationId: string; sourceOrder?: number }[];
};
export type DocxAgentDrawing = { id?: string; resourceId?: string; drawingId?: string; partPath?: string; chart?: Chart; diagram?: Diagram };
type Block = { id?: string; runs?: readonly { image?: DocxAgentDrawing; text?:string; fieldId?:string }[]; rows?: readonly { cells: readonly { blocks: readonly Block[] }[] }[] };
type Control = Fields & { contentControlId: string; text: string; dataBinding?: Fields; listItems?: readonly Fields[] };
type Style = Fields & { id: string; paragraphFormat?: Fields; runFormat?: Fields };
type Comment = Fields & { id: string; replyToCommentId?: string };
type WordField = Fields & {
  documentProperty?: Fields;
  intrinsic?: Fields;
  id: string; instruction?: string; rawInstruction?: string; nestedFieldIds?: readonly string[];
  instructionSegments?: readonly (string | { fieldId: string })[];
  boundaries?: readonly Fields[];
  interactive?: Fields & { options?: readonly Fields[] };
  legacyForm?: Fields & { options?: readonly (string|undefined)[] };
  mergeField?: Fields;
};
export type DocxAgentObjectWord = {
  blocks: readonly Block[];
  contentControls?: readonly Control[];
  styleSheet?: { partPath?: string; styles: readonly Style[] };
  comments?: readonly Comment[];
  fields?: readonly WordField[];
  bibliography?: WordBibliography;
  fieldDiagnostics?: readonly Fields[];
  databaseFields?: readonly WordField[];
  mailMergeSource?: Fields & { columns?: readonly string[]; records?: readonly unknown[] };
};

export { docxObjectScopes };
import { docxObjectScopes } from '@mokrew/contracts/docx-read';
export type DocxObjectScope = typeof docxObjectScopes[number];

function compact(record: object | undefined, keys: readonly string[]) {
  const output: Fields = {};
  for (const key of keys) {
    const descriptor:TypedPropertyDescriptor<unknown>|undefined=record && Object.getOwnPropertyDescriptor(record,key);
    const value=descriptor?.value;
    if (typeof value === 'string') output[key] = excerpt(value);
    else if (typeof value === 'number' || typeof value === 'boolean') output[key] = value;
  }
  return output;
}

function excerpt(text?: string, limit = 512) {
  if (text === undefined || text.length <= limit) return text;
  return text.slice(0, limit).replace(/[\uD800-\uDBFF]$/u, '') + '…';
}

function page<T>(items: readonly T[], offset: number, limit: number) {
  const end = Math.min(items.length, offset + limit);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined, items: items.slice(offset, end) };
}

function requireObject<T>(items: readonly T[], id: string, key: (item: T) => string|undefined, scope: DocxObjectScope) {
  const [result, duplicate] = items.filter(item => key(item) === id);
  if (duplicate) throw Object.assign(new Error(`当前 Word AST 的 ${scope} 中对象 ${id} 不唯一，请重新定位`),
    {code:'docx-ambiguous-reference'});
  if (!result) throw new Error(`当前 Word AST 的 ${scope} 中没有对象 ${id}`);
  return result;
}

type LocatedDrawing = DocxAgentDrawing & { paragraphId?: string };

function *wordDrawings(blocks: readonly Block[]): Generator<LocatedDrawing, void, void> {
  for (const block of blocks) {
    for (const { image } of block.runs ?? []) {
      if (image) yield { ...image, ...optionalField('paragraphId', block.id) };
    }
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* wordDrawings(cell.blocks);
  }
}

function summarizeChart({ id, drawingId, paragraphId, partPath, chart }: DocxAgentDrawing & { chart: Chart; paragraphId?: string }) {
  return {
    id: drawingId ?? id, drawingId, paragraphId, partPath, title: excerpt(chart.title), format: chart.format,
    plotTypes: [...new Set(chart.plots.map(plot => plot.type))],
    ...(chart.axes?.length ? {axes:chart.axes.slice(0, 16).map(axis =>
      compact(axis,['id','type','position','crossesAxisId','labelOffset']))} : {}),
    seriesCount: chart.plots.reduce((total, plot) => total + plot.series.length, 0),
    workbook: compact(chart.workbook, ['kind', 'partPath', 'relationshipId']),
    dataSource:chart.workbook?.kind==='embedded'?'embedded':chart.workbook?.kind==='external'?'external-cached':'cache-only',
    operations:chart.workbook?.kind==='embedded'?['word.updateChart']:[],
    ...(chart.workbook?.kind==='external'?{restriction:'external-workbook-not-refreshed'}:{}),
  };
}

function summarizeControl(control: Control) {
  return {
    id: control.contentControlId, text: excerpt(control.text),
    ...compact(control, ['sourcePartPath', 'title', 'tag', 'type', 'lock', 'formattingAllowed', 'level', 'parentContentControlId', 'paragraphId', 'tableId', 'rowId', 'cellId', 'checked', 'selectedValue', 'showingPlaceholder', 'placeholderDocumentPart']),
    ...(control.buildingBlock ? {buildingBlock:compact(object(control.buildingBlock),['gallery','category','unique'])} : {}),
    ...(control.webExtension ? {webExtension:compact(object(control.webExtension),['created','linked','state'])} : {}),
    choiceCount: control.listItems?.length ?? 0,
  };
}

function summarizeStyle(style: Style) {
  return { id: style.id, ...compact(style, ['name', 'type', 'basedOn', 'nextStyle', 'link', 'default', 'inheritanceCycle',
    'priority', 'quickFormat', 'hidden', 'semiHidden', 'unhideWhenUsed', 'locked',
    'duplicateId', 'missingParent', 'invalidParentType', 'invalidNext', 'invalidLink']) };
}

function readDiagrams(word: DocxAgentObjectWord, id: string | undefined, offset: number, limit: number) {
  const diagrams = [...wordDrawings(word.blocks)].filter((item): item is LocatedDrawing & { diagram: Diagram } => Boolean(item.diagram));
  const summary = ({ drawingId, id, paragraphId, diagram }: typeof diagrams[number]) => ({
    id: drawingId ?? id, drawingId, paragraphId,
    ...compact(diagram, ['layoutType', 'canAppendNode']),
    parts: compact(diagram.parts, ['data', 'drawing', 'layout', 'quickStyle', 'colors']),
  });
  if (id === undefined) {
    const list = page(diagrams, offset, limit);
    return { ...list, items: list.items.map(summary) };
  }
  const drawing = requireObject(diagrams, id, item => item.drawingId ?? item.id, 'diagrams');
  const edges = new Map(drawing.diagram.connections.filter(edge => edge.type === 'parent-of').map(edge => [edge.destinationId, edge]));
  const nodes = page(drawing.diagram.nodes.filter(node => node.type === 'node' || node.type === 'document'), offset, limit);
  const definitions=drawing.diagram.definitions?.map(definition=>({
    part:definition.part,...(definition.issue?{issue:definition.issue}:{}),
    ...page(definition.options, offset, limit),
  }));
  return { diagram: {...summary(drawing), ...(definitions?{definitions}:{})}, ...nodes, items: nodes.items.map(node => ({
    id: node.id, ...compact(node, ['type', 'text']), parentId: edges.get(node.id)?.sourceId, order: edges.get(node.id)?.sourceOrder,
  })) };
}

const summarizeComment = (comment: Comment) => ({
  id: comment.id, ...compact(comment, ['partPath','author', 'date', 'dateUtc', 'durableId', 'commentParagraphId', 'anchorKind', 'text', 'resolved', 'replyToCommentId', 'startParagraphId', 'endParagraphId',
    'startOffset', 'endOffset', 'referenceParagraphId', 'referenceOffset']),
});

function readComments(comments: readonly Comment[], id: string | undefined, offset: number, limit: number) {
  const entries = id === undefined ? comments.filter(comment => !comment.replyToCommentId) : comments.filter(comment => comment.replyToCommentId === id);
  const list = page(entries, offset, limit);
  return {
    ...(id === undefined ? {} : { comment: summarizeComment(requireObject(comments, id, item => item.id, 'comments')) }),
    ...list, items: list.items.map(summarizeComment),
  };
}

const summarizeField = (field: WordField) => ({
  id: field.id,
  ...(field.intrinsic ? {intrinsic:compact(field.intrinsic,['text','level','direction','codePoint','fontSize','fontFamily','fixedLine'])} : {}),
  ...(field.documentProperty ? {documentProperty:compact(field.documentProperty,['name','source','propertyId','valueType','available'])} : {}),
  ...(field.mergeField ? {mergeField:compact(field.mergeField,['kind','name','mapped','sourceColumn','unmatched','fallback'])} : {}),
  ...(field.cache?{cache:field.cache,operations:field.locked?[]:
    [field.id.startsWith('word:database:')?'word.refreshDatabaseField':/^RD(?:\s|$)/iu.test((field.instruction ?? "").trim())
      ?'word.refreshReferencedContents':'word.refreshLinkedField']}:{}),
  ...compact(field, ['type', 'representation', 'instruction', 'code', 'result', 'href', 'linkTip', 'locked', 'dirty', 'preserveReason', 'paragraphId', 'endParagraphId', 'ordinal', 'sourceStartOrder', 'sourceOrder', 'sourcePartPath']),
});

function readBibliography(model:WordBibliography | undefined, id:string | undefined, offset:number, limit:number) {
  const sources = model?.sources ?? [];
  const ambiguous = new Set(model?.ambiguousTags);
  const summarize = (source:BibliographySource) => ({
    id:source.tag, ambiguous:ambiguous.has(source.tag), authorCount:source.authors.length,
    ...compact(source,['partPath','title','type','year','locale','corporateAuthor']),
    ...compact(source.values,['Guid','Month','Day']),
  });
  if (id === undefined) {
    const list = page(sources,offset,limit);
    return {style:model?.style,...list,items:list.items.map(summarize)};
  }
  const source = requireObject(sources,id,item=>item.tag,'bibliography');
  const authors = page(source.authors,offset,limit);
  return {style:model?.style,source:{...summarize(source),
    ...compact(source.values,['City','Publisher','JournalName','Volume','Issue','Pages','Edition'])},
    ...authors,items:authors.items.map(person=>compact(person,['first','middle','last']))};
}

function readFields(word: DocxAgentObjectWord, id: string | undefined, offset: number, limit: number) {
  const fields = word.databaseFields?.length?[...(word.fields??[]),...word.databaseFields]:word.fields??[];
  if (id !== undefined) {
    const database=word.databaseFields?.find(item=>item.id===id);
    if(database)return {field:summarizeField(database),...page([],offset,limit)};
    const field = requireObject(fields, id, item => item.id, 'fields');
    const nested = page(field.nestedFieldIds ?? [], offset, limit);
    const segments = page(field.instructionSegments ?? [field.rawInstruction ?? field.instruction ?? ''], offset, limit);
    const node = fieldDependencies(word).nodes.get(id);
    if (!node) throw new Error('Missing DOCX field dependencies for ' + id);
    const reason=node.problem ?? (node.resultMismatch ? (field.instruction?.trimStart().startsWith('=') ? 'formula-result-mismatch' : 'bookmark-result-mismatch')
      : node.dirty ? (field.dirty ? 'field-marked-dirty' : 'upstream-field-dirty') : undefined);
    const dependencies = { sources: node.sources.map(item => ({ ...item })), dirty: node.dirty || !!node.resultMismatch,
      ...(reason ? {reason} : {}),
      inputs: page(node.inputs,offset,limit), consumers: page(node.consumers,offset,limit),
      ...(node.problem ? { problem: node.problem } : {}) };
    const table=node.tableFormula && {...node.tableFormula.summary,blankHandling:'skip',
      cells:page(node.tableFormula.cells,offset,limit)};
    const choices = field.interactive?.options && page(field.interactive.options,offset,limit);
    const entries = field.legacyForm?.options && page(field.legacyForm.options,offset,limit);
    return { ...(table?{tableFormula:table}:{}), field: { ...summarizeField(field), locked:field.locked===true,
      ...(field.intrinsic?.equation ? {equation:field.intrinsic.equation} : {}),
      ...(field.interactive ? { interactive: { ...compact(field.interactive,['kind','prompt','bookmark','defaultValue','once','literal','style','tip']),
        ...(choices ? { options: { ...choices,items:choices.items.map(entry=>compact(entry,['id','name','category'])) } } : {}) } } : {}),
      ...(field.legacyForm ? { legacyForm: { ...compact(field.legacyForm,['type','name','enabled','calcOnExit','entryMacro','exitMacro','inputType','maxLength','format','checked','defaultValue','defaultIndex','selectedIndex']),
        ...(entries ? { options:{ ...entries,items:entries.items.map(item=>excerpt(item)) } } : {}) } } : {}),
      hasCachedResult:typeof field.result==='string' && (field.representation!=='complex' || !!field.boundaries?.some(item=>item.kind==='separate')) }, dependencies, ...nested,
      nextOffset: nested.nextOffset ?? segments.nextOffset ?? dependencies.inputs.nextOffset ?? dependencies.consumers.nextOffset ?? table?.cells.nextOffset ?? choices?.nextOffset ?? entries?.nextOffset,
      syntax: {
      ...segments,
      ...(node.expression ? {expression:structuredClone(node.expression)} : {}),
      items: segments.items.map(segment => typeof segment === 'string'
        ? { kind: 'text', text: excerpt(segment) } : { kind: 'field', id: segment.fieldId }),
      boundaries: (field.boundaries ?? []).map(boundary => compact(boundary, ['kind', 'ordinal', 'paragraphId'])),
    } };
  }
  const list = page(fields, offset, limit);
  const data = word.mailMergeSource;
  return { ...list, items: list.items.map(summarizeField),
    ...(word.fieldDiagnostics?.length ? {diagnostics:page(word.fieldDiagnostics,offset,limit)} : {}), ...(data ? { mailMergeSource: {
    ...compact(data, ['kind', 'sourceName', 'recipientProblem']), columnCount: data.columns?.length, recordCount: data.records?.length,
  } } : {}) };
}

export function readDocxAgentObjects(word: DocxAgentObjectWord, scope: DocxObjectScope, id: string | undefined,
  offset: number, limit: number, points?: PointSelection): Fields {
  if (scope === 'diagrams') return readDiagrams(word, id, offset, limit);
  if (scope === 'comments') return readComments(word.comments ?? [], id, offset, limit);
  if (scope === 'fields') return readFields(word, id, offset, limit);
  if (scope === 'bibliography') return readBibliography(word.bibliography, id, offset, limit);
  if (scope === 'charts') {
    const charts = [...wordDrawings(word.blocks)].filter((item): item is LocatedDrawing & { chart: Chart } => Boolean(item.chart));
    if (id === undefined) {
      const list = page(charts, offset, limit);
      return { ...list, items: list.items.map(summarizeChart) };
    }
    const drawing = requireObject(charts, id, item => item.drawingId ?? item.id, scope);
    if (points) {
      const series = drawing.chart.plots[points.plotIndex]?.series[points.seriesIndex];
      if (!series) throw new RangeError('当前图表中没有指定的 plotIndex 和 seriesIndex');
      // Series summaries retain their 8-value sample. Point queries page over
      // the actual vectors without manufacturing zeroes for shorter ones.
      const { categories, values, xValues, yValues, bubbleSizes } = series;
      const total = Math.max(series.valuePointCount ?? 0, series.categoryPointCount ?? 0,
        series.xPointCount ?? 0, series.yPointCount ?? 0, series.bubbleSizePointCount ?? 0,
        ...[categories, values, xValues, yValues, bubbleSizes].map(list => list?.length ?? 0));
      // Each cache has independent gaps. Seek once per vector, then walk only
      // the requested page. Never allocate to a declared c:ptCount.
      function vector<T>(data:readonly T[] | undefined, indexes?:readonly number[]) {
        let slot = 0;
        while (indexes && slot < indexes.length && itemAt(indexes, slot) < offset) slot++;
        return (index:number) => !indexes ? data?.[index] : indexes[slot] === index ? data?.[slot++] : undefined;
      }
      const category = vector(categories, series.categoryIndexes), value = vector(values, series.valueIndexes);
      const x = vector(xValues, series.xIndexes), y = vector(yValues, series.yIndexes);
      const size = vector(bubbleSizes, series.bubbleSizeIndexes);
      const levels = series.categoryLevels?.slice(0,64).map(points => {
        let slot=0;
        for (const point of points) {
          if (typeof point==='string' || point.index>=offset) break;
          slot++;
        }
        return (index:number) => {
          const point=points[slot];
          if (point && typeof point==='object' && point.index===index) {
            slot++;
            return point.value;
          }
          return undefined;
        };
      });
      const end = Math.min(total, offset + limit);
      const items: { index: number; category: ReturnType<typeof category>; value: ReturnType<typeof value>;
        categoryLevels?: (string | number | undefined)[]; x: ReturnType<typeof x>; y: ReturnType<typeof y>;
        bubbleSize: ReturnType<typeof size> }[] = [];
      for (let index = offset; index < end; index++) {
        items.push({ index, category: category(index), value: value(index),
          ...(levels ? { categoryLevels:levels.map(read=>read(index)) } : {}),
          x: x(index), y: y(index), bubbleSize: size(index) });
      }
      return { id, ...points, offset, total, nextOffset: end < total ? end : undefined, items };
    }
    const series = drawing.chart.plots.flatMap((plot, plotIndex) => plot.series.map((item, seriesIndex) => ({ item, plotIndex, seriesIndex })));
    const filtered = drawing.chart.plots.flatMap((plot,plotIndex) => (plot.filteredSeries ?? []).map(item => ({
      plotIndex, ...compact(item,['index','order']), name:excerpt(item.name,80), count:item.valuePointCount ?? item.values?.length ?? 0,
    })));
    const list = page(series, offset, limit);
    const {options,userShapes,drawingOptions} = drawing.chart;
    return { chart: { ...summarizeChart(drawing),
        ...(drawing.chart.extensions?.length ? {extensions:page(drawing.chart.extensions,offset,limit)} : {}),
        ...(filtered.length ? {filteredSeries:page(filtered,offset,limit)} : {}),
        ...(drawingOptions?.length ? {drawingOptions:page(drawingOptions,offset,limit)} : {}),
        ...(userShapes ? { userShapes:{...userShapes,members:userShapes.members?.slice(0,64),count:userShapes.members?.length} } : {}),
        ...(options?.length ? { options:options.slice(0,128), optionCount:options.length } : {}) },
      ...list, items: list.items.map(({ item, plotIndex, seriesIndex }) => ({
      plotIndex, seriesIndex, ...compact(drawing.chart.plots[plotIndex], ['gapWidth', 'gapDepth', 'overlap']),
      ...compact(item, ['name', 'nameFormula', 'categoryFormula', 'valueFormula', 'xFormula', 'yFormula', 'bubbleSizeFormula']),
      categories: item.categories?.slice(0, 8).map(value => excerpt(typeof value==='string' ? value : value.value, 80)), categoryCount: item.categoryPointCount ?? item.categories?.length ?? 0,
      ...(item.categoryIndexes ? { categoryIndexes:item.categoryIndexes.slice(0, 8) } : {}),
      values: item.values?.slice(0, 8), valueCount: item.valuePointCount ?? item.values?.length ?? 0,
      ...(item.valueIndexes ? { valueIndexes:item.valueIndexes.slice(0, 8) } : {}),
    })) };
  }
  if (scope === 'controls') {
    const controls = word.contentControls ?? [];
    if (id === undefined) {
      const list = page(controls, offset, limit);
      return { ...list, items: list.items.map(summarizeControl) };
    }
    const control = requireObject(controls, id, item => item.contentControlId, scope);
    const options = page(control.listItems ?? [], offset, limit);
    const members = isList(control.memberIds) ? page(control.memberIds, offset, limit) : undefined;
    const extension = object(control.webExtension).bindings;
    const links = isList(extension) ? page(extension,offset,limit) : undefined;
    const summary = summarizeControl(control);
    return { control: { ...summary,
      ...(links ? {webExtension:{...summary.webExtension,bindings:links.items.map(link=>compact(object(link),['id','type','partPath'])),count:links.total}} : {}),
      ...(members ? { members } : {}),
      binding: compact(control.dataBinding, ['storeItemId', 'xpath', 'prefixMappings', 'connected', 'matchedNodeCount', 'customXmlPartPath', 'value', 'storeItemChecksum', 'checksumStatus']),
    }, ...options, nextOffset: options.nextOffset ?? members?.nextOffset ?? links?.nextOffset,
    items: options.items.map(item => compact(item, ['displayText', 'value'])) };
  }
  const styles = word.styleSheet?.styles ?? [];
  if (id === undefined) {
    const list = page(styles, offset, limit);
    return { ...list, items: list.items.map(summarizeStyle) };
  }
  const style = requireObject(styles, id, item => item.id, scope);
  return { style: { ...summarizeStyle(style),
    paragraphFormat: compact(style.paragraphFormat, ['alignment', 'leftIndent', 'rightIndent', 'firstLineIndent', 'spaceBefore', 'spaceAfter', 'lineSpacing']),
    runFormat: compact(style.runFormat, ['bold', 'italic', 'fontFamily', 'fontSize', 'color', 'underline', 'highlight']),
  } };
}
