import { pptxTransitionDuration } from '@mokrew/document/drawing/pptx-transition';
import { drawingShapeHandleAxes } from '@mokrew/document/drawing/shape-geometry';
import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry';
import { inspectTextStyles, objectCapabilities, slideTemplate } from './inspection.js';
import { inspectPptxQuality } from './quality.js';
import { pptxSearchMatches } from './search.js';
import { pptxTimingRecords } from './timingStructure.js';
import type { TimingSlide } from './timingStructure.js';
import { assertPptxPresentationAst } from './model.js';
import type { PptxPresentationSnapshot } from './model.js';
import type { PptxPaperSize } from './auxiliaryPaper.js';
import type { PptxChartSeriesSources } from './chartSources.js';
import type { PptxChartAppearance } from './chartAppearance.js';
import { pptxMediaPlaybackDefaults } from './mediaPlayback.js';
import type { PptxDrawingAction } from './drawingAction.js';
import type { PptxModel3d } from './model3d.js';
import { pptxMathOverview, selectPptxOfficeMath } from './mathSelection.js';
import type { PptxMathProjection } from './mathSelection.js';
import type { PptxDiagramProjection } from './diagram.js';

type Fields = Readonly<Record<string, unknown>>;
type TextRun = Fields & { readonly text?: string; readonly math?: PptxMathProjection };
type TextBody = {
  readonly properties?: Fields;
  readonly paragraphs: readonly (Fields & { readonly text?: string; readonly runs?: readonly TextRun[] })[];
};
type Cell = Fields & {
  readonly id: string; readonly row: number; readonly column: number; readonly text?: string;
  readonly textBody?: TextBody; readonly rowSpan?: number; readonly columnSpan?: number;
};
export type Shape = Fields & {
  readonly workbookAst?: import('@mokrew/document/drawing/chart-workbook').ChartWorkbookAst;
  readonly bounds?: import('@mokrew/document/drawing/drawing-frame').DrawingBounds;
  readonly geometry?: DrawingGeometrySource & { readonly handles?: readonly unknown[] };
  readonly id: string;
  readonly type: string;
  readonly name?: string;
  readonly meta?: { readonly nodeId?: string; readonly sourceAnchor?: Fields };
  readonly text?: string;
  readonly textBody?: TextBody;
  readonly clickAction?: PptxDrawingAction;
  readonly hoverAction?: PptxDrawingAction;
  readonly mediaCaptions?: readonly Fields[];
  readonly mediaBookmarks?: readonly Fields[];
  readonly pictureEffects?: readonly Fields[];
  readonly children?: readonly Shape[];
  readonly rows?: readonly { readonly id?: string; readonly height?: number; readonly cells: readonly Cell[] }[];
  readonly columns?: readonly { readonly id?: string; readonly width?: number }[];
  readonly chartAppearance?: PptxChartAppearance;
  readonly diagram?: PptxDiagramProjection;
  readonly series?: readonly (Fields & {
    readonly categories?: readonly unknown[];
    readonly values?: readonly unknown[];
    readonly bubbleSizes?: readonly unknown[];
    readonly sources?: PptxChartSeriesSources;
  })[];
};
type Comment = Fields & {
  readonly id: string;
  readonly text?: string;
  readonly meta: { readonly nodeId: string; readonly sourceAnchor?: Fields };
  readonly replies?: readonly Comment[];
  readonly reactions?: readonly Fields[];
};
export type Slide = TimingSlide & {
  readonly directElements?: readonly Shape[];
  readonly id: string;
  readonly name?: string;
  readonly partPath: string;
  readonly hidden?: boolean;
  readonly elements: readonly Shape[];
  readonly inheritedElements?: readonly Shape[];
  readonly models3d?: readonly PptxModel3d[];
  readonly animations?: readonly Fields[];
  readonly timingNodeIds?: readonly string[];
  readonly comments?: readonly Comment[];
  readonly modernComments?: readonly Comment[];
  readonly notes?: { readonly partPath?: string; readonly text?: string };
  readonly layout?: { readonly partPath: string; readonly name?: string; readonly type?: string };
  readonly master?: { readonly partPath: string; readonly name?: string };
  readonly theme?: { readonly partPath: string; readonly name?: string; readonly fonts?: Fields };
  readonly background?: Fields;
  readonly backgroundOrigin?: string;
  readonly directBackground?: Fields;
  readonly tableStyleThemeKey?: string;
  readonly transition?: Fields;
  readonly transitionFallback?: Fields;
};
type AuxiliaryMaster = {
  readonly partPath: string;
  readonly name?: string;
  readonly elements: readonly Shape[];
  readonly headerFooter?: Fields;
  readonly printLayout?: Fields;
};
type SlideDesign = {
  readonly id?: string;
  readonly partPath: string;
  readonly name?: string;
  readonly type?: string;
  readonly preserve?: boolean;
  readonly background?: Fields;
  readonly theme?: { readonly partPath: string; readonly name?: string; readonly colorSchemeName?: string;
    readonly colors?: Fields; readonly fontSchemeName?: string; readonly fonts?: Fields };
  readonly elements: readonly Shape[];
};
type SlideMaster = SlideDesign & { readonly layoutPartPaths: readonly string[] };
type SlideDesignLayout = SlideDesign & { readonly master?: { readonly partPath: string }; readonly effectiveElements?: readonly Shape[] };
export type Presentation = {
  readonly package?: { readonly properties?: { readonly custom?: readonly Fields[] };
    readonly specialParts?: { readonly signatures?: readonly unknown[] } };
  readonly conformance: 'strict' | 'transitional';
  readonly partPath: string;
  readonly slideSize: { readonly width: number; readonly height: number };
  readonly notesSize: PptxPaperSize;
  readonly notesMasters: readonly AuxiliaryMaster[];
  readonly handoutMasters: readonly AuxiliaryMaster[];
  readonly printProperties?: Fields;
  readonly slides: readonly Slide[];
  readonly masters: readonly SlideMaster[];
  readonly layouts: readonly SlideDesignLayout[];
  readonly themes: readonly unknown[];
  readonly tableStyles?: { readonly defaultId?: string; readonly themes:Readonly<Record<string, Fields>> };
};
type LocatedShape = { shape: Shape; parentShapeId?: string; groupPath: readonly string[]; position: number };

function record(value: unknown): Fields {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('请选择有效的 PPTX AST 查询范围。');
  return value as Fields;
}

function integer(value: unknown, fallback: number, label: string, minimum = 0): number {
  if (value === undefined) return fallback;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < minimum) throw new RangeError(label);
  return value;
}

function identifier(value: unknown, label: string): string {
  if (typeof value !== 'string' || !value || value.length > 256) throw new TypeError(label);
  return value;
}

function window<T, U>(values: readonly T[], offset: number, limit: number, project: (value: T, index: number) => U) {
  const items = values.slice(offset, offset + limit).map((value, index) => project(value, index + offset));
  return { total: values.length, offset, ...(offset + items.length < values.length ? { nextOffset: offset + items.length } : {}), items };
}

function shapeGeometrySelection(shape: Shape, options: Fields, offset: number, limit: number) {
  const { geometry, bounds } = shape;
  if (!geometry || !bounds) return undefined;
  const paths = geometry.source?.paths ?? [];
  const pathSummary = ({ width, height, fill, stroke, commands }: typeof paths[number], path: number) =>
    ({ path, width, height, fill, stroke, stepCount: commands.length });
  const summary = {
    kind: geometry.kind, preset: geometry.preset, pathCount: paths.length,
    adjustments: window(geometry.adjustments, offset, limit, guide => guide),
    handles: window(geometry.handles ?? [], offset, limit, (_, handle) => ({
      handle, axes: drawingShapeHandleAxes(geometry, bounds.width, bounds.height, handle),
    })),
  };
  if (options.pathIndex === undefined) return { ...summary, paths: window(paths, offset, limit, pathSummary) };
  const pathIndex = integer(options.pathIndex, 0, 'PPTX 路径序号必须为非负整数。');
  const path = paths[pathIndex];
  if (!path) throw new Error('PPTX 形状路径已失效或不存在。');
  return { ...summary, path: { ...pathSummary(path, pathIndex), steps: window(path.commands, offset, limit,
    ({ kind, points, arc }, step) => ({ step, kind, points: points.slice(0, 3).map(({ x, y }, point) => ({ point, x, y })), arc })) } };
}

function excerpt(text = '', max = 320) {
  return text.length > max ? { text: text.slice(0, max), textLength: text.length } : { text };
}

function* shapes(elements: readonly Shape[], groupPath: readonly string[] = []): Generator<LocatedShape> {
  for (const [position, shape] of elements.entries()) {
    yield { shape, parentShapeId: groupPath.at(-1), groupPath, position };
    if (shape.children) yield* shapes(shape.children, [...groupPath, shape.id]);
  }
}

function slideSummary(slide: Slide, position: number) {
  return {
    slideId: slide.id, nodeId: `pptx:slide:${slide.id}`, page: position + 1, name: slide.name, hidden: slide.hidden === true,
    sourcePart: slide.partPath, layout: slide.layout, master: slide.master, theme: slide.theme,
    background: slide.background, backgroundOrigin: slide.backgroundOrigin, authoredBackground: slide.directBackground,
  };
}

function shapeSummary(slide: Slide, { shape, parentShapeId, groupPath, position }: LocatedShape, includeText = true) {
  return {
    slideId: slide.id, shapeId: shape.id, nodeId: shape.meta?.nodeId ?? `pptx:shape:${slide.id}:${shape.id}`,
    sourcePart: slide.partPath, sourceAnchor: shape.meta?.sourceAnchor, parentShapeId, groupPath, position, type: shape.type, name: shape.name, bounds: shape.bounds,
    ...(typeof shape.title === 'string' ? { title: excerpt(shape.title, 480).text } : {}),
    ...(typeof shape.description === 'string' ? { description: excerpt(shape.description, 1000).text } : {}),
    ...(typeof shape.decorative === 'boolean' ? { decorative: shape.decorative } : {}),
    ...(includeText && shape.text !== undefined ? excerpt(shape.text) : {}),
  };
}

function mediaSummary(shape: Shape, offset: number, limit: number) {
  if (shape.type !== 'video' && shape.type !== 'audio') return shape.media;
  return {
    mimeType: shape.mimeType,
    externalSource: shape.externalSource,
    sourceRelationshipId: shape.activeMediaRelationshipId ?? shape.relationshipId,
    legacyRelationshipId: shape.activeMediaRelationshipId ? shape.relationshipId : undefined,
    extensionRelationshipId: shape.mediaExtensionRelationshipId,
    posterResourceId: shape.posterResourceId,
    posterRelationshipId: shape.posterRelationshipId,
    posterMimeType: shape.posterMimeType,
    posterExternalSource: shape.posterExternalSource,
    trim: shape.mediaTrim,
    playback: shape.playback ?? pptxMediaPlaybackDefaults(shape.type),
    captions: window(shape.mediaCaptions ?? [], offset, limit, caption => caption),
    bookmarks: window(shape.mediaBookmarks ?? [], offset, limit, bookmark => bookmark),
  };
}

function attachmentSummary(shape: Shape) {
  if (shape.type !== 'embedded-object' || !shape.embeddedObject) return undefined;
  const embedded = shape.embeddedObject as Fields;
  const fallback = embedded.fallback as Fields | undefined;
  return {
    kind: embedded.kind, name: embedded.name, programId: embedded.programId, showAsIcon: embedded.showAsIcon,
    sourcePartPath: embedded.sourcePartPath, sourceRelationshipType: embedded.sourceRelationshipType,
    relationshipId: embedded.relationshipId, externalTarget: embedded.externalTarget,
    mimeType: embedded.mimeType, byteLength: embedded.byteLength,
    ...(fallback ? { fallback: { resourceId: fallback.resourceId, relationshipId: fallback.relationshipId, mimeType: fallback.mimeType } } : {}),
  };
}

function inkSummary(shape: Shape, offset: number, limit: number) {
  const ink = shape.ink as {
    partPath: string;
    brushes: readonly { id?: string; color?: string; width?: number; height?: number }[];
    traces: readonly { id?: string; type?: string; brushRef?: string; points: readonly { x: number; y: number }[] }[];
    bounds?: Fields;
  };
  return {
    sourcePart: ink.partPath, bounds: ink.bounds,
    brushes: window(ink.brushes, 0, 24, ({ id, color, width, height }) => ({ id, color, width, height })),
    traces: window(ink.traces, offset, limit, ({ id, type, brushRef, points }) => ({
      id, type, brushRef, pointCount: points.length, points: points.slice(0, 24),
    })),
  };
}

function chartSeries(series: NonNullable<Shape['series']>[number], offset: number, limit: number, cacheLevel: number) {
  const pointCount = Math.max(series.categories?.length ?? 0, series.values?.length ?? 0, series.bubbleSizes?.length ?? 0);
  const points = Array.from({ length: Math.max(0, Math.min(limit, pointCount - offset)) }, (_, index) => {
    const position = index + offset;
    return { index: position, category: series.categories?.[position], value: series.values?.[position], bubbleSize: series.bubbleSizes?.[position] };
  });
  return {
    index: series.index, order: series.order, name: series.name, nameFormula: series.nameFormula,
    categoryFormula: series.categoryFormula, valueFormula: series.valueFormula,
    ...(series.sources ? { sources: Object.fromEntries(Object.entries(series.sources).map(([role, source]) => [role, {
      kind: source.kind, formula: source.formula, literal: source.literal,
      ...(source.cache ? { cache: { kind: source.cache.kind, count: source.cache.count, formatCode: source.cache.formatCode,
        levelCount: source.cache.levels.length, level: cacheLevel,
        points: window(source.cache.levels[cacheLevel] ?? [], offset, limit, point => ({ index: point.index, ...excerpt(point.value, 480) })),
      } } : {}),
    }])) } : {}),
    points: { total: pointCount, offset, ...(offset + points.length < pointCount ? { nextOffset: offset + points.length } : {}), items: points },
  };
}

function commentSummary(comment: Comment, textLimit: number) {
  return {
    commentId: comment.id, nodeId: comment.meta.nodeId, sourceAnchor: comment.meta.sourceAnchor,
    kind: comment.kind === 'modern' || comment.status !== undefined ? 'modern' : 'legacy',
    status: comment.status, authorId: comment.authorId, authorName: comment.authorName,
    authorInitials: comment.authorInitials, createdAt: comment.createdAt, position: comment.position,
    anchor: comment.anchor, title: comment.title, startDate: comment.startDate, dueDate: comment.dueDate,
    assignedAuthorIds: comment.assignedAuthorIds, completionPercent: comment.completionPercent,
    replyCount: comment.replies?.length ?? 0, reactionCount: comment.reactions?.length ?? 0,
    ...(comment.text === undefined ? {} : excerpt(comment.text, textLimit)),
  };
}

function commentSelection(slide: Slide, options: Fields, offset: number, limit: number) {
  const comments = [...(slide.comments ?? []), ...(slide.modernComments ?? [])];
  if (options.commentId === undefined) return { comments: window(comments, offset, limit, comment => commentSummary(comment, 480)) };
  const id = identifier(options.commentId, '需要有效的 PPTX 批注 ID。');
  const matching = comments.filter(comment => comment.meta.nodeId === id || comment.id === id);
  if (matching.length !== 1) throw new Error('PPTX 批注已失效、不存在或 ID 重复，请用列表中返回的 nodeId。');
  const comment = matching[0]!;
  return {
    comment: commentSummary(comment, 2000),
    replies: window(comment.replies ?? [], offset, limit, reply => commentSummary(reply, 1000)),
  };
}

function auxiliaryMasterSelection(presentation: Presentation, options: Fields, offset: number, limit: number) {
  const roster = [...presentation.notesMasters.map(master => ({ kind: 'notes', master })),
    ...presentation.handoutMasters.map(master => ({ kind: 'handout', master }))];
  const size = presentation.notesSize;
  const describeMaster = ({ kind, master }: typeof roster[number]) => ({
    kind, name: master.name, sourcePart: master.partPath, masterPartPath: master.partPath,
    nodeId: `pptx:auxiliary-master:${master.partPath}`, headerFooter: master.headerFooter, printLayout: master.printLayout,
  });
  if (options.masterPartPath === undefined) {
    if (options.shapeId !== undefined) throw new TypeError('读取辅助母版形状需要 masterPartPath。');
    return { paperSize: size, masters: window(roster, offset, limit, describeMaster) };
  }
  const partPath = identifier(options.masterPartPath, '需要有效的 PPTX 备注或讲义母版部件路径。');
  const entry = roster.find(item => item.master.partPath === partPath);
  if (!entry) throw new Error('PPTX 备注或讲义母版不存在，请重新读取母版列表。');
  const contents = [...shapes(entry.master.elements)];
  const describeDrawing = ({ shape, parentShapeId, position }: LocatedShape) => ({
    nodeId: `pptx:auxiliary-master:${partPath}:shape:${shape.id}`,
    sourceAnchor: { containerId: 'pptx-package', locator: `${partPath}#shape=${shape.id}` },
    shapeId: shape.id, parentShapeId, position, type: shape.type, name: shape.name,
    bounds: shape.bounds, placeholder: shape.placeholder,
    ...(shape.text === undefined ? {} : excerpt(shape.text)),
  });
  const master = describeMaster(entry);
  if (options.shapeId === undefined) return { paperSize: size, master, shapes: window(contents, offset, limit, describeDrawing) };
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 辅助母版形状 ID。');
  const matches = contents.filter(item => item.shape.id === shapeId);
  if (matches.length !== 1) throw new Error('PPTX 辅助母版形状已失效、不存在或 ID 重复。');
  return { paperSize: size, master, shape: describeDrawing(matches[0]!) };
}

function slideDesignSelection(presentation: Presentation, options: Fields, offset: number, limit: number) {
  const layoutPath = options.layoutPartPath === undefined ? undefined : identifier(options.layoutPartPath, '需要有效的 PPTX 版式部件路径。');
  const masterPath = options.masterPartPath === undefined ? undefined : identifier(options.masterPartPath, '需要有效的 PPTX 幻灯片母版部件路径。');
  const describe = (part: SlideDesign) => ({
    nodeId: `pptx:design:${part.partPath}`, id: part.id, partPath: part.partPath, name: part.name,
    type: part.type, preserve: part.preserve, background: part.background,
    theme: part.theme && {
      partPath: part.theme.partPath, name: part.theme.name, colorSchemeName: part.theme.colorSchemeName,
      colors: part.theme.colors, fontSchemeName: part.theme.fontSchemeName, fonts: part.theme.fonts,
    },
  });
  if (!layoutPath && !masterPath) {
    if (options.shapeId !== undefined) throw new TypeError('读取母版或版式形状需要指定部件路径。');
    return { masters: window(presentation.masters, offset, limit, master => ({ ...describe(master), layoutCount: master.layoutPartPaths.length })) };
  }
  const layout = layoutPath ? presentation.layouts.find(item => item.partPath === layoutPath) : undefined;
  if (layoutPath && !layout) throw new Error('PPTX 版式不存在，请重新读取布局列表。');
  const master = presentation.masters.find(item => item.partPath === (masterPath ?? layout?.master?.partPath));
  if (masterPath && (!master || layout && layout.master?.partPath !== masterPath)) throw new Error('PPTX 幻灯片母版不存在或版式不属于该母版。');
  const part = layout ?? master;
  if (!part) throw new Error('PPTX 母版或版式不存在。');
  const contents = [...shapes(layout?.effectiveElements ?? part.elements)];
  const describeShape = ({ shape, parentShapeId, position }: LocatedShape) => ({
    nodeId: `pptx:design:${part.partPath}:shape:${shape.id}`, shapeId: shape.id, parentShapeId, position,
    type: shape.type, name: shape.name, bounds: shape.bounds, placeholder: shape.placeholder,
    ...(shape.text === undefined ? {} : excerpt(shape.text)),
  });
  const selected = layout ? { layout: { ...describe(layout), masterPartPath: layout.master?.partPath } }
    : { master: describe(part), layouts: window((master?.layoutPartPaths ?? []).flatMap(path => {
      const child = presentation.layouts.find(item => item.partPath === path);
      return child ? [child] : [];
    }), offset, limit, describe) };
  if (options.shapeId === undefined) return { ...selected, shapes: window(contents, offset, limit, describeShape) };
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 母版或版式形状 ID。');
  const matches = contents.filter(item => item.shape.id === shapeId);
  if (matches.length !== 1) throw new Error('PPTX 母版或版式形状已失效、不存在或 ID 重复。');
  return { ...selected, shape: describeShape(matches[0]!) };
}


function validTextBoundary(text: string, start: number, end: number): boolean {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > text.length) return false;
  const parts = new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text);
  return [start, end].every(index => index === text.length || parts.containing(index)?.index === index);
}

function richTextSelection(body: TextBody | undefined, options: Fields, offset: number, limit: number) {
  const paragraphs = body?.paragraphs ?? [];
  // Use the same absolute coordinates as Editor, including breaks and the
  // single line feed between paragraphs. Pagination never resets the offset.
  let cursor = 0;
  const starts = paragraphs.map(p => {
    const start = cursor;
    cursor += (p.text?.length ?? 0) + 1;
    return start;
  });
  const offsets = { unit: 'utf16', endExclusive: true, length: Math.max(0, cursor - 1) };
  function runsFor(paragraph: number) {
    let start = starts[paragraph]!;
    return (paragraphs[paragraph]?.runs ?? []).map((run, index) => {
      const range = { start, end: start + (run.text?.length ?? 0) };
      start = range.end;
      return { run, range, index, paragraph };
    });
  }
  function describe({ run, range, index, paragraph }: ReturnType<typeof runsFor>[number]) {
    const { math, ...style } = run;
    return { ...style, index, paragraph, range, ...excerpt(run.text, 1000),
      ...(math ? { math: pptxMathOverview(math) } : {}) };
  }
  if (options.range !== undefined) {
    if (options.paragraph !== undefined) throw new TypeError('请按段落或文字范围查询，不能同时指定。');
    const { start, end } = record(options.range);
    const text = paragraphs.map(p => p.text ?? '').join('\n');
    if (typeof start !== 'number' || typeof end !== 'number' || !validTextBoundary(text, start, end)) {
      throw new RangeError('文字范围越界或截断了字符。');
    }
    if (end - start > 8000) throw new RangeError('单次文字范围超过 8000 个 UTF-16 单元，请缩小范围。');
    const selected = paragraphs.flatMap((_p, i) => runsFor(i).filter(item =>
      start < end && item.range.end > start && item.range.start < end));
    return { offsets, range: { start, end }, text: text.slice(start, end), runs: window(selected, offset, limit, item => {
      const range = { start: Math.max(start, item.range.start), end: Math.min(end, item.range.end) };
      const { text: _original, ...style } = item.run;
      return describe({ ...item, range, run: { ...style, text: text.slice(range.start, range.end) } });
    }) };
  }
  if (options.paragraph !== undefined) {
    const paragraph = integer(options.paragraph, 0, 'PPTX 段落序号必须为非负整数。');
    const block = paragraphs[paragraph];
    if (!block) throw new Error('PPTX 段落已失效或不存在。');
    const start = starts[paragraph]!;
    return { offsets, paragraph, range: { start, end: start + (block.text?.length ?? 0) }, ...excerpt(block.text, 2000),
      runs: window(runsFor(paragraph), offset, limit, describe) };
  }
  return { properties: body?.properties, offsets, paragraphs: window(paragraphs, offset, limit,
    ({ text, runs: _runs, ...format }, index) => {
      const start = starts[index]!;
      return { ...format, index, range: { start, end: start + (text?.length ?? 0) }, ...excerpt(text, 2000),
        runs: window(runsFor(index), 0, 100, describe) };
    }) };
}

function tableCell(shape: Shape, requested: unknown): Cell {
  const id = identifier(requested, '需要有效的单元格 ID。');
  if (shape.type !== 'table') throw new Error('请选择 PPTX 表格形状。');
  const matches = shape.rows?.flatMap(row => row.cells.filter(cell => cell.id === id));
  if (matches?.length !== 1) throw new Error('PPTX 表格单元格已失效或不存在。');
  return matches[0]!;
}

function describeCell(table: Shape, cell: Cell, detail = false) {
  const { id, row, column, rowSpan, columnSpan, horizontalMerge, verticalMerge, fill } = cell;
  const rows = table.rows!;
  let top = row, left = column;
  while (top > 0 && rows[top]?.cells[left]?.verticalMerge) top--;
  while (left > 0 && rows[top]?.cells[left]?.horizontalMerge) left--;
  const owner = rows[top]?.cells[left];
  if (!owner || top + (owner.rowSpan ?? 1) <= row || left + (owner.columnSpan ?? 1) <= column) {
    throw new Error('表格合并区域缺少有效的起点。');
  }
  const covered = owner !== cell;
  return { id, row, column, rowId: rows[row]?.id, columnId: table.columns?.[column]?.id,
    rowSpan, columnSpan, horizontalMerge, verticalMerge, ownerCellId: owner.id, covered,
    ...(covered ? {} : excerpt(cell.text, detail ? 4096 : 1000)), fill,
    ...(detail ? { rowHeight: rows[row]?.height, columnWidth: table.columns?.[column]?.width,
      borders: cell.borders ?? cell.lines, marginLeft: cell.marginLeft, marginRight: cell.marginRight,
      marginTop: cell.marginTop, marginBottom: cell.marginBottom, textProperties: cell.textBody?.properties } : {}) };
}

// Resolve references against one live snapshot, even when the canvas is closed.
// A selection carries addresses only. Never trust supplied display text.
export function readPptxSelection(input: unknown, selection: unknown) {
  assertPptxPresentationAst(input);
  const { presentation } = input as PptxPresentationSnapshot<Presentation>;
  const anchor = record(selection);
  const unavailable = () => new Error('文档选区已失效，请重新选择');
  if (anchor.format !== 'pptx' || typeof anchor.slideId !== 'string' || !Array.isArray(anchor.shapes)
      || !anchor.shapes.length || new Set(anchor.shapes).size !== anchor.shapes.length
      || anchor.shapes.some(id => typeof id !== 'string' || !id) || anchor.cell && anchor.range) throw unavailable();
  const pages = presentation.slides.filter(page => page.id === anchor.slideId);
  if (pages.length !== 1) throw unavailable();
  const selected = new Map<string, Shape>();
  const requested = new Set(anchor.shapes);
  for (const { shape } of shapes(pages[0]!.elements)) {
    if (!requested.has(shape.id)) continue;
    if (selected.has(shape.id)) throw unavailable();
    selected.set(shape.id, shape);
  }
  if (selected.size !== requested.size) throw unavailable();
  if (anchor.cell !== undefined) {
    const table = selected.get(anchor.shapes[0])!;
    const cells = table.rows?.flatMap(row => row.cells).filter(cell => cell.id === anchor.cell);
    if (selected.size !== 1 || table.type !== 'table' || cells?.length !== 1) throw unavailable();
    return cells[0]!.text ?? '';
  }
  if (anchor.range !== undefined) {
    const { shapeId, start, end } = record(anchor.range);
    const content = typeof shapeId === 'string' ? selected.get(shapeId)?.text : undefined;
    if (typeof content !== 'string' || typeof start !== 'number' || typeof end !== 'number'
        || !validTextBoundary(content, start, end)) throw unavailable();
    return content.slice(start, end);
  }
  return anchor.shapes.map(id => selected.get(id)!.text).filter(Boolean).join('\n');
}

export function readPptxAgentView(input: unknown, selector?: unknown, fallbackPage?: unknown) {
  assertPptxPresentationAst(input);
  const ast = input as PptxPresentationSnapshot<Presentation>;
  const { presentation } = ast;
  const options: Fields = selector === undefined ? {} : record(selector);
  const scope = options.scope ?? (fallbackPage === undefined ? 'overview' : 'slide');
  const offset = integer(options.offset, 0, 'PPTX 查询偏移必须为非负整数。');
  const limit = Math.min(100, integer(options.limit, 24, 'PPTX 查询数量必须为正整数。', 1));
  const result = (pptx: Fields) => ({ kind: 'pptx.ast-selection', pptx: { scope, ...pptx } });

  if (scope === 'overview' || scope === 'slides') {
    return result({
      conformance: presentation.conformance, sourcePart: presentation.partPath, slideSize: presentation.slideSize,
      ...(scope === 'overview' ? {
        masterCount: presentation.masters.length, layoutCount: presentation.layouts.length,
        themeCount: presentation.themes.length, resourceCount: ast.resourcePaths.length,
        ...(presentation.printProperties ? { printProperties: presentation.printProperties } : {}),
      } : {}),
      slides: window(presentation.slides, offset, limit, slideSummary),
    });
  }
  if (scope === 'search') {
    const query = options.query;
    if (typeof query !== 'string' || !query.trim() || query.length > 512) throw new TypeError('请输入 1 至 512 个字符的搜索词。');
    const page = options.page ?? fallbackPage;
    const selectedPage = page === undefined ? undefined : integer(page, 1, '页码无效。', 1);
    if (selectedPage !== undefined && (selectedPage > presentation.slides.length ||
        fallbackPage !== undefined && selectedPage !== fallbackPage)) throw new RangeError('搜索页码越界或不匹配。');
    const items = [];
    let index = 0;
    for (const match of pptxSearchMatches(presentation, query, selectedPage, true)) {
      if (index++ < offset) continue;
      if (items.length === limit) return result({ matches: { items, offset, nextOffset: offset + limit } });
      items.push({ ...match, target: match.cell ? 'cell' : match.shape ? 'shape' : 'notes' });
    }
    return result({ matches: { items, offset, total: index } });
  }
  if (scope === 'resources') {
    return result({ resources: window(ast.resourcePaths, offset, limit,
      partPath => ({ partPath, mimeType: ast.resourceMimeTypes?.[partPath] })) });
  }
  if (scope === 'auxiliary-master') return result(auxiliaryMasterSelection(presentation, options, offset, limit));
  if (scope === 'master') return result(slideDesignSelection(presentation, options, offset, limit));
  if (scope === 'quality' && options.page === undefined && options.slideId === undefined && fallbackPage === undefined) {
    return result(inspectPptxQuality(presentation, ast.resourcePaths, undefined, offset, limit, options.issueKind));
  }
  if (scope === 'styles' && options.page === undefined && options.slideId === undefined && fallbackPage === undefined) {
    return result(inspectTextStyles(presentation, undefined, offset, limit));
  }
  if (!['quality', 'styles', 'capabilities', 'template', 'slide', 'shape', 'text', 'math', 'table', 'chart', 'notes', 'timing', 'comments', 'model3d', 'diagram'].includes(String(scope))) {
    throw new TypeError('不支持的 PPTX AST 查询范围。');
  }
  const requestedSlideId = options.slideId === undefined ? undefined : identifier(options.slideId, '需要有效的 PPTX 幻灯片 ID。');
  const position = requestedSlideId === undefined
    ? integer(options.page ?? fallbackPage, 1, 'PPTX 页码必须为正整数。', 1) - 1
    : presentation.slides.findIndex(slide => slide.id === requestedSlideId);
  const slide = presentation.slides[position];
  if (!slide) throw new Error('PPTX 幻灯片已失效或不存在，请重新读取演示文稿。');
  if (requestedSlideId !== undefined && presentation.slides.some((page, i) => i !== position && page.id === requestedSlideId)) {
    throw new Error('PPTX 幻灯片 ID 重复，请重新选择。');
  }
  if (options.page !== undefined && position + 1 !== options.page ||
      fallbackPage !== undefined && position + 1 !== fallbackPage) throw new Error('PPTX 页码与幻灯片 ID 不匹配。');
  if (scope === 'styles') return result(inspectTextStyles(presentation, position, offset, limit));
  if (scope === 'quality') return result(inspectPptxQuality(presentation, ast.resourcePaths, position, offset, limit, options.issueKind));
  const info = slideSummary(slide, position);
  if (scope === 'template') {
    const layout = options.layoutPartPath === undefined ? undefined : identifier(options.layoutPartPath, '需要有效的版式路径。');
    const master = options.masterPartPath === undefined ? undefined : identifier(options.masterPartPath, '需要有效的母版路径。');
    const { slots, ...design } = slideTemplate(presentation, slide, layout, master);
    return result({ slide: info, ...design, slots: window(slots, offset, limit, value => value) });
  }
  if (scope === 'model3d') {
    const shapeId = options.shapeId === undefined ? undefined : identifier(options.shapeId, '需要有效的 PPTX 三维模型形状 ID。');
    const models = slide.models3d ?? [];
    const matches = shapeId === undefined ? models : models.filter(model => model.drawingId === shapeId || model.primaryDrawingId === shapeId);
    return result({ slide: info, models: window(matches, offset, limit, model => model) });
  }
  if (scope === 'comments') return result({ slide: info, ...commentSelection(slide, options, offset, limit) });
  if (scope === 'notes') {
    const lines = (slide.notes?.text ?? '').split('\n');
    return result({ slide: info, notes: { sourcePart: slide.notes?.partPath, lines: window(lines, offset, limit, line => excerpt(line, 2000)) } });
  }
  if (scope === 'timing') {
    const nodes = options.detail === true || typeof options.query === 'string'
      ? window(pptxTimingRecords(slide, options.query), offset, limit, node => node) : undefined;
    return result({ slide: info, transition: slide.transition,
      ...(slide.transition ? { effectiveDurationMs: pptxTransitionDuration(slide.transition) } : {}),
      ...(slide.transitionFallback ? { transitionFallback: slide.transitionFallback } : {}),
      ...(nodes ? { nodes } : {}),
      timing: window(slide.timingNodeIds ?? [], offset, limit, id => ({ id })),
      animations: window(slide.animations ?? [], offset, limit, item => item) });
  }
  if (scope === 'slide') {
    return result({
      slide: info,
      shapes: window([...shapes(slide.elements)], offset, limit, located => shapeSummary(slide, located)),
      inheritedShapeCount: slide.inheritedElements?.length ?? 0,
    });
  }
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 形状 ID。');
  const locatedShapes = [...shapes(slide.elements)].filter(({ shape }) => shape.id === shapeId);
  if (locatedShapes.length > 1) throw new Error('PPTX 形状 ID 重复，请重新选择。');
  const located = locatedShapes[0];
  if (!located) throw new Error('PPTX 形状已失效或不存在，请重新读取幻灯片。');
  const shape = located.shape;
  const target = shapeSummary(slide, located, scope !== 'text' || options.range === undefined);
  if (scope === 'capabilities') {
    if (options.seriesIndex !== undefined) integer(options.seriesIndex, 0, '图表系列序号必须为非负整数。');
    if (options.pointIndex !== undefined) integer(options.pointIndex, 0, '图表数据点序号必须为非负整数。');
    const cell = options.cellId === undefined ? undefined : tableCell(shape, options.cellId);
    const parents = [...shapes(slide.elements)].filter(item => located.groupPath.includes(item.shape.id)).map(item => item.shape);
    return result({ slide: info, shape: target,
      capabilities: objectCapabilities(presentation, shape, options, ast.signatureRemoval === true, cell, parents) });
  }
  if (scope === 'diagram') {
    const diagram = shape.diagram;
    if (!diagram) throw new Error('选中的形状没有原生 PPTX 图示。');
    const nodeId = options.nodeId === undefined ? undefined : identifier(options.nodeId, '需要有效的 PPTX 图示节点 ID。');
    const byId = new Map(diagram.nodes.map(node => [node.id, node]));
    const hierarchy = new Map(diagram.hierarchy?.map(({ id, depth, parentId, canPromote, canDemote }) =>
      [id, { depth, parentId, canPromote, canDemote }]));
    const nodes = nodeId ? diagram.nodes.filter(node => node.id === nodeId)
      : diagram.semanticOrder.flatMap(id => byId.get(id) ?? []);
    const edges = nodeId ? diagram.connections.filter(edge => edge.sourceId === nodeId || edge.destinationId === nodeId)
      : diagram.connections;
    if (nodeId && nodes.length !== 1) throw new Error('PPTX 图示节点已失效或不存在，请重新读取图示。');
    return result({ slide: info, shape: target, sourceParts: diagram.parts, appearance: diagram.appearance,
      canInsert: diagram.canInsert, canSplit: diagram.canSplit, layout: diagram.layout && { id: diagram.layout.id, name: diagram.layout.name },
      styleName: diagram.styleName, colorName: diagram.colorName,
      nodes: window(nodes, offset, limit, ({ text, ...node }) => ({ ...node, ...excerpt(text, 4096), hierarchy: hierarchy.get(node.id) })),
      ...(options.detail === true ? { connections: window(edges, offset, limit, edge => edge) } : {}),
    });
  }
  if (scope === 'math') return result({ slide: info, shape: target, ...selectPptxOfficeMath(shape.textBody, options, offset, limit) });
  if (scope === 'text') {
    const cell = options.cellId === undefined ? undefined : tableCell(shape, options.cellId);
    if (cell?.horizontalMerge || cell?.verticalMerge) throw new Error('请使用表格合并起点的单元格 ID。');
    return result({ slide: info, shape: target, ...(cell ? { cellId: cell.id } : {}),
      ...richTextSelection(cell ? cell.textBody : shape.textBody, options, offset, limit) });
  }
  if (scope === 'table') {
    if (shape.type !== 'table') throw new Error('请选择 PPTX 表格形状。');
    const rows = shape.rows ?? [];
    if (options.cellId !== undefined) {
      return result({ slide: info, shape: target, cell: describeCell(shape, tableCell(shape, options.cellId), true) });
    }
    const cells = rows.flatMap(row => row.cells);
    const catalog = presentation.tableStyles;
    const palette = catalog?.themes[slide.tableStyleThemeKey ?? slide.theme?.partPath ?? 'default'] ?? catalog?.themes.default;
    const styleId = typeof shape.styleId === 'string' ? shape.styleId : catalog?.defaultId;
    return result({ slide: info, shape: target, rows: rows.length, columns: shape.columns?.length ?? 0,
      appearance: {
        styleId, style:shape.inlineTableStyle ?? (styleId ? palette?.[styleId.toUpperCase()] : undefined),
        fill:shape.tableFill, rightToLeft:shape.rightToLeft,
        firstRow:shape.firstRow, lastRow:shape.lastRow, firstColumn:shape.firstColumn, lastColumn:shape.lastColumn,
        bandedRows:shape.bandedRows, bandedColumns:shape.bandedColumns,
      },
      cells: window(cells, offset, limit, cell => describeCell(shape, cell)) });
  }
  if (scope === 'chart') {
    if (shape.type !== 'chart') throw new Error('请选择 PPTX 图表形状。');
    const index = integer(options.seriesIndex, 0, '图表系列序号必须为非负整数。');
    const cacheLevel = integer(options.cacheLevel, 0, '图表缓存层级必须为非负整数。');
    const series = shape.series?.[index];
    if (!series) throw new Error('PPTX 图表系列已失效或不存在。');
    let sourceCell;
    if (options.address !== undefined) {
      const address = options.address;
      if (typeof address !== 'string' || address.length > 447) throw new TypeError('需要本地工作表名称和单元格地址。');
      const split = address.lastIndexOf('!');
      const sheetName = address.slice(0, split).replace(/^'|'$/gu, '').replaceAll("''", "'").toLowerCase();
      const cellAddress = address.slice(split + 1);
      if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}$/iu.test(cellAddress)) throw new Error('PPTX 图表源单元格地址无效。');
      const reference = cellAddress.replaceAll('$', '').toUpperCase();
      const sheet = shape.workbookAst?.sheets.find(item => item.name.toLowerCase() === sheetName);
      if (split < 1 || !sheet || !Object.hasOwn(sheet.cells, reference)) {
        throw new Error('PPTX 图表源单元格不存在或无法访问。');
      }
      const cell = sheet.cells[reference]!;
      sourceCell = { sheet: sheet.name, reference, value: cell.value, formula: cell.formula,
        writable: !sheet.protected && !shape.workbookAst!.signed && !cell.formula };
    }
    const appearance = shape.chartAppearance;
    const appearanceSeries = appearance?.series.find(item => item.index === series.index);
    return result({ slide: info, shape: target, chart: { type: shape.chartType, title: shape.title, source: shape.sourceWorkbook, ...(sourceCell ? { sourceCell } : {}),
      canChangeChartType: shape.canChangeChartType,
      seriesCount: shape.series?.length ?? 0, series: { ...chartSeries(series, offset, limit, cacheLevel),
        marker: appearanceSeries?.marker, labels: appearanceSeries?.labels,
        ...(appearanceSeries?.points.length ? { pointLabels: window(appearanceSeries.points, offset, limit, value => value) } : {}),
      },
      ...(appearance ? { appearance: {
        plot: appearance.plot, valueAxisId: appearance.valueAxisId, scale: appearance.scale, logScaleAllowed: appearance.logScaleAllowed,
        minorGridlines: appearance.minorGridlines, dataTable: appearance.dataTable, layout: appearance.layout, style: appearance.style,
        axisTitles: appearance.axisTitles, axisTitleTargets: appearance.axisTitleTargets, legend: appearance.legend, labels: appearance.labels,
      } } : {}),
    } });
  }
  return result({ slide: info, shape: { ...target,
    rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
    locks: shape.locks, placeholder: shape.placeholder, placeholderSources: shape.placeholderSources, fill: shape.fill,
    ...(options.detail === true || options.pathIndex !== undefined ? { geometry: shapeGeometrySelection(shape, options, offset, limit) } : {}),
    ...(options.detail === true && shape.appearance3d ? { appearance3d: shape.appearance3d } : {}),
    resourceId: shape.resourceId, relationshipId: shape.relationshipId, partPath: shape.partPath,
    ...(shape.clickAction ? { clickAction: shape.clickAction } : {}),
    ...(shape.hoverAction ? { hoverAction: shape.hoverAction } : {}),
    ...(shape.type === 'image' ? { pictureSources: shape.pictureSources, crop: shape.crop,
      transparency: shape.transparency,
      pictureEffects: shape.pictureEffects && window(shape.pictureEffects, offset, limit, effect => effect),
      naturalSize: shape.naturalSize, title: shape.title, description: shape.description } : {}),
    media: mediaSummary(shape, offset, limit), embeddedObject: attachmentSummary(shape),
    ...(shape.type === 'ink' && shape.ink ? { ink: inkSummary(shape, offset, limit) } : {}),
    startConnection: shape.startConnection, endConnection: shape.endConnection,
    childCount: shape.children?.length ?? 0, paragraphCount: shape.textBody?.paragraphs.length ?? 0,
  } });
}
