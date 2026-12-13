import { fieldDependencies } from './fieldDependencies.js';

type Fields = Record<string, unknown>;
type ChartSeries = Fields & { name?: string; categories?: readonly string[]; values?: readonly number[] };
type Chart = { format: string; title?: string; workbook?: Fields; plots: readonly { type: string; series: readonly ChartSeries[] }[] };
type Diagram = Fields & {
  parts?: Fields;
  nodes: readonly (Fields & { id: string; type: string })[];
  connections: readonly { type: string; sourceId: string; destinationId: string; sourceOrder?: number }[];
};
export type DocxAgentDrawing = { id: string; drawingId?: string; partPath?: string; chart?: Chart; diagram?: Diagram };
type Block = { id?: string; runs?: readonly { image?: DocxAgentDrawing; text?:string; fieldId?:string }[]; rows?: readonly { cells: readonly { blocks: readonly Block[] }[] }[] };
type Control = Fields & { contentControlId: string; text: string; dataBinding?: Fields; listItems?: readonly Fields[] };
type Style = Fields & { id: string; paragraphFormat?: Fields; runFormat?: Fields };
type Comment = Fields & { id: string; replyToCommentId?: string };
type WordField = Fields & {
  id: string; instruction?: string; nestedFieldIds?: readonly string[];
  instructionSegments?: readonly (string | { fieldId: string })[];
  boundaries?: readonly Fields[];
};
export type DocxAgentObjectWord = {
  blocks: readonly Block[];
  contentControls?: readonly Control[];
  styleSheet?: { styles: readonly Style[] };
  comments?: readonly Comment[];
  fields?: readonly WordField[];
  databaseFields?: readonly WordField[];
  mailMergeSource?: Fields & { columns?: readonly string[]; records?: readonly unknown[] };
};

export { docxObjectScopes };
import { docxObjectScopes } from '@mokrew/contracts/docx-read';
export type DocxObjectScope = typeof docxObjectScopes[number];

function compact(record: Fields | undefined, keys: readonly string[]) {
  const output: Fields = {};
  for (const key of keys) {
    const value = record?.[key];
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

function requireObject<T>(items: readonly T[], id: string, key: (item: T) => string, scope: DocxObjectScope) {
  const result = items.find(item => key(item) === id);
  if (!result) throw new Error(`当前 Word AST 的 ${scope} 中没有对象 ${id}`);
  return result;
}

type LocatedDrawing = DocxAgentDrawing & { paragraphId?: string };

function *wordDrawings(blocks: readonly Block[]): Generator<LocatedDrawing> {
  for (const block of blocks) {
    for (const { image } of block.runs ?? []) {
      if (image) yield { ...image, paragraphId: block.id };
    }
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* wordDrawings(cell.blocks);
  }
}

function summarizeChart({ id, drawingId, paragraphId, partPath, chart }: DocxAgentDrawing & { chart: Chart; paragraphId?: string }) {
  return {
    id: drawingId ?? id, drawingId, paragraphId, partPath, title: excerpt(chart.title), format: chart.format,
    plotTypes: [...new Set(chart.plots.map(plot => plot.type))],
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
    ...compact(control, ['sourcePartPath', 'title', 'tag', 'type', 'lock', 'level', 'parentContentControlId', 'paragraphId', 'tableId', 'rowId', 'cellId', 'checked', 'selectedValue', 'showingPlaceholder', 'placeholderDocumentPart']),
    choiceCount: control.listItems?.length ?? 0,
  };
}

function summarizeStyle(style: Style) {
  return { id: style.id, ...compact(style, ['name', 'type', 'basedOn', 'nextStyle', 'link', 'default', 'inheritanceCycle',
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
  return { diagram: summary(drawing), ...nodes, items: nodes.items.map(node => ({
    id: node.id, ...compact(node, ['type', 'text']), parentId: edges.get(node.id)?.sourceId, order: edges.get(node.id)?.sourceOrder,
  })) };
}

const summarizeComment = (comment: Comment) => ({
  id: comment.id, ...compact(comment, ['author', 'date', 'text', 'resolved', 'replyToCommentId', 'startParagraphId', 'endParagraphId',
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
  ...(field.cache?{cache:field.cache,operations:field.locked?[]:
    [field.id.startsWith('word:database:')?'word.refreshDatabaseField':'word.refreshLinkedField']}:{}),
  ...compact(field, ['type', 'representation', 'instruction', 'code', 'result', 'locked', 'paragraphId', 'ordinal', 'sourcePartPath']),
});

function readFields(word: DocxAgentObjectWord, id: string | undefined, offset: number, limit: number) {
  const fields = word.databaseFields?.length?[...(word.fields??[]),...word.databaseFields]:word.fields??[];
  if (id !== undefined) {
    const database=word.databaseFields?.find(item=>item.id===id);
    if(database)return {field:summarizeField(database),...page([],offset,limit)};
    const field = requireObject(fields, id, item => item.id, 'fields');
    const nested = page(field.nestedFieldIds ?? [], offset, limit);
    const segments = page(field.instructionSegments ?? [field.instruction ?? ''], offset, limit);
    const node = fieldDependencies(word).nodes.get(id)!;
    const dependencies = { sources: node.sources.map(item => ({ ...item })), dirty: node.dirty,
      inputs: page(node.inputs,offset,limit), consumers: page(node.consumers,offset,limit),
      ...(node.problem ? { problem: node.problem } : {}) };
    return { field: summarizeField(field), dependencies, ...nested, syntax: {
      ...segments,
      items: segments.items.map(segment => typeof segment === 'string'
        ? { kind: 'text', text: excerpt(segment) } : { kind: 'field', id: segment.fieldId }),
      boundaries: (field.boundaries ?? []).map(boundary => compact(boundary, ['kind', 'ordinal'])),
    } };
  }
  const list = page(fields, offset, limit);
  const data = word.mailMergeSource;
  return { ...list, items: list.items.map(summarizeField), ...(data ? { mailMergeSource: {
    ...compact(data, ['kind', 'sourceName']), columnCount: data.columns?.length, recordCount: data.records?.length,
  } } : {}) };
}

export function readDocxAgentObjects(word: DocxAgentObjectWord, scope: DocxObjectScope, id: string | undefined, offset: number, limit: number): Fields {
  if (scope === 'diagrams') return readDiagrams(word, id, offset, limit);
  if (scope === 'comments') return readComments(word.comments ?? [], id, offset, limit);
  if (scope === 'fields') return readFields(word, id, offset, limit);
  if (scope === 'charts') {
    const charts = [...wordDrawings(word.blocks)].filter((item): item is LocatedDrawing & { chart: Chart } => Boolean(item.chart));
    if (id === undefined) {
      const list = page(charts, offset, limit);
      return { ...list, items: list.items.map(summarizeChart) };
    }
    const drawing = requireObject(charts, id, item => item.drawingId ?? item.id, scope);
    const series = drawing.chart.plots.flatMap((plot, plotIndex) => plot.series.map((item, seriesIndex) => ({ item, plotIndex, seriesIndex })));
    const list = page(series, offset, limit);
    return { chart: summarizeChart(drawing), ...list, items: list.items.map(({ item, plotIndex, seriesIndex }) => ({
      plotIndex, seriesIndex, ...compact(item, ['name', 'nameFormula', 'categoryFormula', 'valueFormula', 'xFormula', 'yFormula', 'bubbleSizeFormula']),
      categories: item.categories?.slice(0, 8).map(value => excerpt(value, 80)), categoryCount: item.categories?.length ?? 0,
      values: item.values?.slice(0, 8), valueCount: item.values?.length ?? 0,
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
    return { control: { ...summarizeControl(control),
      ...(Array.isArray(control.memberIds) ? { members: page(control.memberIds, offset, limit) } : {}),
      binding: compact(control.dataBinding, ['storeItemId', 'xpath', 'prefixMappings', 'connected', 'matchedNodeCount', 'customXmlPartPath', 'value']),
    }, ...options, items: options.items.map(item => compact(item, ['displayText', 'value'])) };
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
