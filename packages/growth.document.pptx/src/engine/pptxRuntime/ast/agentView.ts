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
import { playbackVisibility } from './agentPlayback.js';
import { chartSharing } from './chartSharing.js';
import type { CustomXmlItem } from './customXml.js';
import { extendedType } from './extendedProperties.js';
import { resolvePptxTable } from '@mokrew/pptx-shared/pptx-table-style';
import { sheetRange, sheetSeriesCell } from '@mokrew/document/sheet-layout';
import { pptxSlideLabel } from './slideLabel.js';
import { pptxSlideRemoval } from './slideRemoval.js';
import { pptxEffectPlayback, pptxAdvanceSettings, pptxSlideSchedule } from '@mokrew/pptx-shared/pptx-timeline';
import { pptxReadingOrder } from '@mokrew/pptx-shared/pptx-reading-order';
import { pptxShowOrder } from '@mokrew/pptx-shared/pptx-show';
import { editablePptxExtensionTransition, PPTX_STANDARD_TRANSITION_TYPES } from '../presentation/transitionValidation.js';
import { pptxTransitionDuration, pptxTransitionPlayback } from '@mokrew/pptx-shared/pptx-transition';
import { drawingShapeHandleAxes } from '@mokrew/document/drawing/shape-geometry';
import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry';
import { effectivePptxRun } from './textCascade.js';
import { inspectTextStyles, objectCapabilities, slideTemplate } from './inspection.js';
import { inspectPptxRegion } from './region.js';
import { inspectPptxQuality } from './quality.js';
import { textBoundaries } from './textBoundaries.js';
import { pptxSearchMatches } from './search.js';
import { pptxTimingRecords } from './timingStructure.js';
import type { TimingSlide } from './timingStructure.js';
import { assertPptxPresentationAst } from './model.js';
import type { PptxPresentationSnapshot } from './model.js';
import type { PptxPaperSize } from './auxiliaryPaper.js';
import { inspectChartAxisIds } from './chartAxisIds.js';
import { validChartStyle } from './chartAppearance.js';
import type { PptxChartSeriesSources, PptxChartLabels, PptxChartLabelExtensions } from './chartSources.js';
import type { PptxChartAppearance, PptxChartSeriesFilter } from './chartAppearance.js';
import { staticMediaReview } from './agentPageReview.js';
import type { PptxDrawingAction } from './drawingAction.js';
import { tableIdentity, isCellKey } from './tableIdentity.js';
import { projectZoom,type PptxZoom } from './slideAlternatives.js';
import { staticModelPreview, type PptxModel3d } from './model3d.js';
import { pptxMathOverview, selectPptxOfficeMath } from './mathSelection.js';
import type { PptxMathProjection } from './mathSelection.js';
import type { PresentationDrawing } from '../presentationTypes.js';

type Fields = Readonly<Record<string, unknown>>;
type TextRun = Fields & import('../presentationTypes.js').PresentationCharacterStyle & { readonly text?: string; readonly math?: PptxMathProjection };
type TextBody = {
  readonly properties?: Fields;
  readonly paragraphs: readonly (Fields & { readonly text?: string; readonly defaultRunProperties?: import('../presentationTypes.js').PresentationCharacterStyle; readonly defaultRunSources?:Fields; readonly runs?: readonly TextRun[] })[];
};
type Cell = Fields & {
  readonly id: string; readonly row: number; readonly column: number; readonly text?: string;
  readonly textBody?: TextBody; readonly rowSpan?: number; readonly columnSpan?: number;
};
export type Shape = Fields & {
  readonly ink?: {
    partPath: string;
    brushes: readonly { id?: string; color?: string; width?: number; height?: number; properties?: readonly Fields[] }[];
    traces: readonly { id?: string; type?: string; brushRef?: string; points: readonly { x: number; y: number }[] }[];
    bounds?: Fields;
  };
  readonly placeholder?: { readonly type?: string };
  readonly locks?: { readonly noSelect?: boolean };
  readonly embeddedObject?: Fields & { readonly fallback?: Fields; readonly sourcePartPath?: string };
  readonly childBounds?: import('@mokrew/pptx-shared/drawing-frame').DrawingBounds;
  readonly workbookAst?: import('@mokrew/document/drawing/chart-workbook').ChartWorkbookAst;
  readonly bounds?: import('@mokrew/pptx-shared/drawing-frame').DrawingBounds;
  readonly zoom?:PptxZoom;
  readonly drawingExtensions?: readonly import('./drawingExtensions.js').DrawingExtension[];
  readonly designMetadata?: import('./designMetadata.js').DesignMetadata;
  readonly geometry?: DrawingGeometrySource & { readonly handles?: readonly unknown[]; readonly unavailable?: Fields };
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
  readonly effects?: readonly Fields[];
  readonly children?: readonly Shape[];
  readonly rows?: readonly { readonly id?: string; readonly height?: number; readonly cells: readonly Cell[] }[];
  readonly columns?: readonly { readonly id?: string; readonly width?: number }[];
  readonly titleFormula?: string;
  readonly chartAppearance?: PptxChartAppearance;
  readonly stylePart?: Fields;
  readonly colorStyle?: Fields;
  readonly seriesFilter?: PptxChartSeriesFilter;
  readonly chartFields?: readonly import('./chartFields.js').ChartField[];
  readonly seriesPaints?: Readonly<Record<string,Readonly<{ color?:string; scheme?:string }>>>;
  readonly axes?: readonly (Fields & { readonly id: string; readonly crossAxisId?: string })[];
  readonly plotAxisIds?: readonly string[];
  readonly plots?: readonly { editableValues?: boolean; type:string; axisIds:readonly string[]; series:NonNullable<Shape['series']> }[];
  readonly diagram?: PresentationDrawing['diagram'];
  readonly series?: readonly (Fields & {
    readonly categories?: readonly unknown[];
    readonly values?: readonly unknown[];
    readonly bubbleSizes?: readonly unknown[];
    readonly sources?: PptxChartSeriesSources;
    readonly labelExtensions?: PptxChartLabelExtensions;
  })[];
};
type Comment = Fields & {
  readonly id: string;
  readonly text?: string;
  readonly meta: { readonly nodeId: string; readonly sourceAnchor?: Fields };
  readonly replies?: readonly Comment[];
  readonly reactions?: readonly Fields[];
  readonly taskHistory?: readonly Fields[];
};
export type Slide = TimingSlide & {
  readonly designTags?: readonly import('./designMetadata.js').DesignTag[];
  readonly creationId?:number;
  readonly inferredName?: boolean;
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
  readonly showRecording?: { readonly points:readonly Fields[]; readonly events:readonly Fields[]; readonly ambiguous?:boolean };
  readonly comments?: readonly Comment[];
  readonly modernComments?: readonly Comment[];
  readonly notes?: { readonly partPath?: string; readonly text?: string; readonly bodyIssue?: string };
  readonly layout?: { readonly partPath: string; readonly name?: string; readonly type?: string };
  readonly master?: { readonly partPath: string; readonly name?: string };
  readonly theme?: { readonly partPath?: string; readonly name?: string; readonly fonts?: Fields };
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
  readonly theme?: { readonly partPath?: string; readonly name?: string; readonly colorSchemeName?: string; readonly family?:Fields;
    readonly colors?: Fields; readonly fontSchemeName?: string; readonly fonts?: Fields };
  readonly elements: readonly Shape[];
};
type SlideMaster = SlideDesign & { readonly layoutPartPaths: readonly string[] };
type SlideDesignLayout = SlideDesign & { readonly master?: { readonly partPath: string }; readonly effectiveElements?: readonly Shape[] };
export type Presentation = {
  readonly properties?: Fields;
  readonly package?: { readonly customXml?: readonly CustomXmlItem[]; readonly properties?: { readonly custom?: readonly import('./customProperties.js').PptxCustomProperty[]; readonly extended?: Readonly<Record<string, unknown>> };
    readonly specialParts?: { readonly signatures?: readonly unknown[] } };
  readonly conformance: 'strict' | 'transitional';
  readonly declaredConformance?: 'strict' | 'transitional' | 'unknown';
  readonly partPath: string;
  readonly slideSize: { readonly width: number; readonly height: number };
  readonly notesSize: PptxPaperSize;
  readonly notesMasters: readonly AuxiliaryMaster[];
  readonly handoutMasters: readonly AuxiliaryMaster[];
  readonly printProperties?: Fields;
  readonly recentColors?: readonly import('./documentDefaults.js').RecentColor[];
  readonly viewProperties?: Fields & { readonly guides: readonly Fields[]; readonly notesGuides: readonly Fields[] };
  readonly chartTrackingRefBased?: boolean;
  readonly showProperties?: Fields & { readonly selection?: Fields };
  readonly customShows?: readonly { readonly id: string; readonly name: string; readonly slideIds: readonly string[] }[];
  readonly sections?: readonly { readonly id: string; readonly name: string; readonly slideIds: readonly string[] }[];
  readonly slides: readonly Slide[];
  readonly masters: readonly SlideMaster[];
  readonly layouts: readonly SlideDesignLayout[];
  readonly themes: readonly unknown[];
  readonly tableStyles?: { readonly defaultId?: string; readonly themes:Readonly<Record<string, Fields>> };
};
type LocatedShape = { shape: Shape; parentShapeId?: string; groupPath: readonly string[]; position: number };

function record(value: unknown): Fields {
  if (!isObject(value)) throw new TypeError('请选择有效的 PPTX AST 查询范围。');
  return value;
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
    ...(geometry.unavailable ? {unavailable:geometry.unavailable} : {}),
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
  return text.length > max ? { text: text.slice(0, textBoundaries(text).floor(max)), textLength: text.length } : { text };
}

// Creation IDs, unlike the numeric drawing IDs, survive a z-order change.
// Never pick an arbitrary target when a producer duplicated a GUID.
function drawingReferences(elements: readonly Shape[], extension: import('./drawingExtensions.js').DrawingExtension) {
  const {summary}=extension;
  if (summary.kind!=='cxnDERefs' && summary.kind!=='predDERef') return summary;
  const references=Object.fromEntries(Object.entries(summary.attributes).map(([key, guid])=>{
    const targets=[...shapes(elements)].filter(({shape})=>typeof shape.drawingCreationId==='string'
      && shape.drawingCreationId.toUpperCase()===guid.toUpperCase());
    return [key,targets.length===1 ? {shapeId:itemAt(targets, 0).shape.id,groupPath:itemAt(targets, 0).groupPath}
      : {status:targets.length?'ambiguous':'missing'}];
  }));
  return {...summary,references};
}

function* shapes(elements: readonly Shape[], groupPath: readonly string[] = []): Generator<LocatedShape, void, void> {
  for (const [position, shape] of elements.entries()) {
    yield { shape, ...optionalField('parentShapeId', groupPath.at(-1)), groupPath, position };
    if (shape.children) yield* shapes(shape.children, [...groupPath, shape.id]);
  }
}

// Keep every matching ancestor ID in document order, including duplicate
// IDs in malformed decks. Only those drawings can contribute inherited locks.
function capabilityParents(elements: readonly Shape[], path: readonly string[]): Shape[] {
  const parents: Shape[] = [];
  function visit(items: readonly Shape[]) {
    for (const shape of items) {
      if (path.includes(shape.id)) parents.push(shape);
      if (shape.children) visit(shape.children);
    }
  }
  if (path.length) visit(elements);
  return parents;
}

// Model fallback pictures only need the drawing, never the parent path.
// Index in the same depth-first order as shapes(), including repeated IDs.
function modelDrawings(elements: readonly Shape[], index = new Map<string, Shape>()): Map<string, Shape> {
  for (const shape of elements) {
    index.set(shape.id, shape);
    if (shape.children) modelDrawings(shape.children, index);
  }
  return index;
}

// Visit every candidate ID, but only construct the location for the
// requested object. A duplicate at a different depth must still be rejected.
function locateShape(elements:readonly Shape[], id:string, failure?:string) {
  let match: LocatedShape | undefined;
  const parents:string[] = [];
  function visit(items:readonly Shape[]) {
    for (let position=0; position<items.length; position++) {
      const shape=itemAt(items, position);
      if (shape.id === id) {
        if (match) throw new Error(failure ?? 'PPTX 形状 ID 重复，请重新选择。');
        match = { shape, position, groupPath:parents.slice(), ...optionalField('parentShapeId', parents.at(-1)) };
      }
      if (shape.children?.length) {
        parents.push(shape.id);
        visit(shape.children);
        parents.pop();
      }
    }
  }
  visit(elements);
  if (!match) throw new Error(failure ?? 'PPTX 形状已失效或不存在，请重新读取幻灯片。');
  return match;
}

function slideIndexEntry(slide: Slide, position: number) {
  return {
    slideId: slide.id, nodeId: `pptx:slide:${slide.id}`, page: position + 1, name: pptxSlideLabel(slide, position),
    hidden: slide.hidden === true, sourcePart: slide.partPath,
  };
}

function slideSummary(slide: Slide, position: number) {
  return {
    ...(slide.designTags ? {designTags:slide.designTags.slice(0,64)} : {}),
    ...slideIndexEntry(slide, position), layout: slide.layout, master: slide.master, theme: slide.theme,
    background: slide.background, backgroundOrigin: slide.backgroundOrigin, authoredBackground: slide.directBackground,
  };
}

function shapeSummary(slide: Slide, { shape, parentShapeId, groupPath, position }: LocatedShape, includeText = true) {
  return {
    slideId: slide.id, shapeId: shape.id, nodeId: shape.meta?.nodeId ?? `pptx:shape:${slide.id}:${shape.id}`,
    sourcePart: slide.partPath, sourceAnchor: shape.meta?.sourceAnchor, parentShapeId, groupPath, position, type: shape.type, name: shape.name, bounds: shape.bounds,
    ...(typeof shape.title === 'string' ? { title: excerpt(shape.title, 480).text } : {}),
    ...(typeof shape.description === 'string' ? { description: excerpt(shape.description, 1000).text } : {}),
    ...(typeof shape.hidden === 'boolean' ? { hidden: shape.hidden } : {}),
    ...(typeof shape.decorative === 'boolean' ? { decorative: shape.decorative } : {}),
    ...(includeText && shape.text !== undefined ? excerpt(shape.text) : {}),
  };
}

function mediaSummary(shape: Shape, offset: number, limit: number) {
  if (shape.type !== 'video' && shape.type !== 'audio') return shape.media;
  return {
    ...staticMediaReview(shape),
    externalSource: shape.externalSource,
    legacyRelationshipId: shape.activeMediaRelationshipId ? shape.relationshipId : undefined,
    extensionRelationshipId: shape.mediaExtensionRelationshipId,
    posterMimeType: shape.posterMimeType,
    posterExternalSource: shape.posterExternalSource,
    captions: window(shape.mediaCaptions ?? [], offset, limit, caption => caption),
    bookmarks: window(shape.mediaBookmarks ?? [], offset, limit, bookmark => bookmark),
  };
}

function attachmentSummary(shape: Shape, detail: boolean, offset: number, limit: number) {
  if (shape.type !== 'embedded-object' || !shape.embeddedObject) return undefined;
  const embedded = shape.embeddedObject;
  const fallback = embedded.fallback;
  return {
    ...(detail && shape.workbookAst ? { workbook: {
      cells: window(shape.workbookAst.sheets.flatMap(sheet => Object.entries(sheet.cells).map(([cell, data]) => ({sheet, cell, data}))),
        offset, limit, ({sheet, cell, data}) => {
          const {value, formula} = data;
          return {sheet:sheet.name, cell, value, formula,
            writable: !!embedded.editableWorkbook && !shape.locks?.noSelect && !sheet.protected && !formula && value !== undefined};
        }),
    } } : {}),
    kind: embedded.kind, name: embedded.name, programId: embedded.programId, showAsIcon: embedded.showAsIcon,
    sourcePartPath: embedded.sourcePartPath, sourceRelationshipType: embedded.sourceRelationshipType,
    relationshipId: embedded.relationshipId, externalTarget: embedded.externalTarget,
    mimeType: embedded.mimeType, ...(embedded.pendingWorkbook
      ? {pendingWorkbook:true,originalByteLength:embedded.byteLength} : {byteLength:embedded.byteLength}),
    ...(fallback ? { fallback: { resourceId: fallback.resourceId, relationshipId: fallback.relationshipId, mimeType: fallback.mimeType } } : {}),
  };
}

function inkSummary(shape: Shape, offset: number, limit: number) {
  const ink = shape.ink;
  if (!ink) return;
  return {
    sourcePart: ink.partPath, bounds: ink.bounds,
    brushes: window(ink.brushes, 0, 24, ({ id, color, width, height, properties }) => ({
      id, color, width, height,
      ...(properties ? {properties:window(properties,0,24,({name,value,units})=>({name,value,units}))} : {}),
    })),
    traces: window(ink.traces, offset, limit, ({ id, type, brushRef, points }) => ({
      id, type, brushRef, pointCount: points.length, points: points.slice(0, 24),
    })),
  };
}

function projectedChartLabels(labels:PptxChartLabelExtensions, offset:number, limit:number) {
  const describe = (item:PptxChartLabels) => {
    const { fields, text, ...settings } = item;
    return { ...settings, ...(text === undefined ? {} : excerpt(text,480)),
      ...(fields ? { fields:window(fields,0,Math.min(limit,16),field => ({
        id:field.id, formula:field.formula, cached:field.points?.length,
        ...(field.points?.length ? { value:excerpt(itemAt(field.points, 0).value,480) } : {}),
      })) } : {}) };
  };
  return {
    ...(labels.group ? { group:describe(labels.group) } : {}),
    ...(labels.range ? { range:{ formula:labels.range.formula,
      points:window(labels.range.points ?? [],offset,limit,p => ({index:p.index, ...excerpt(p.value,480)})) } } : {}),
    ...(labels.points ? { points:window(labels.points,offset,limit,describe) } : {}),
  };
}

function chartSeries(series: NonNullable<Shape['series']>[number], offset: number, limit: number, cacheLevel: number, indices?: readonly number[]) {
  const pointCount = Math.max(series.categories?.length ?? 0, series.values?.length ?? 0, series.bubbleSizes?.length ?? 0);
  const points = Array.from({ length: Math.max(0, Math.min(limit, pointCount - offset)) }, (_, index) => {
    const position = index + offset;
    return { index: indices?.[position] ?? position, category: series.categories?.[position], value: series.values?.[position], bubbleSize: series.bubbleSizes?.[position] };
  });
  return {
    index: series.index, order: series.order, name: series.name, nameFormula: series.nameFormula,
    categoryFormula: series.categoryFormula, valueFormula: series.valueFormula,
    ...(series.labelExtensions ? { labelExtensions:projectedChartLabels(series.labelExtensions,offset,limit) } : {}),
    ...(series.sources ? { sources: Object.fromEntries(Object.entries(series.sources).map(([role, source]) => [role, {
      kind: source.kind, formula: source.formula, literal: source.literal,
      ...(source.references ? { references:source.references } : {}),
      ...(source.autoCat === undefined ? {} : { autoCat:source.autoCat }),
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
  if (options.commentId === undefined) {
    return { comments: window(comments, offset, limit, comment => ({
      ...commentSummary(comment, 480),
      ...(options.detail === true ? { replies: window(comment.replies ?? [], 0, 3, reply => ({
        ...commentSummary(reply, 320), parentCommentId: comment.id, parentNodeId: comment.meta.nodeId,
      })) } : {}),
    })) };
  }
  const id = identifier(options.commentId, '需要有效的 PPTX 批注 ID。');
  const matching: { comment: Comment; parent?: Comment }[] = [];
  const matches = (comment: Comment) => comment.meta.nodeId === id || comment.id === id;
  for (const comment of comments) {
    if (matches(comment)) matching.push({ comment });
    for (const reply of comment.replies ?? []) if (matches(reply)) matching.push({ comment: reply, parent: comment });
  }
  if (matching.length !== 1) throw new Error('PPTX 批注已失效、不存在或 ID 重复，请用列表中返回的 nodeId。');
  const { comment, parent } = itemAt(matching, 0);
  return {
    comment: { ...commentSummary(comment, 2000), ...(parent ? { parentCommentId: parent.id, parentNodeId: parent.meta.nodeId } : {}),
      ...(comment.taskHistory ? {taskHistory:window(comment.taskHistory,offset,limit,event=>{
        const id=typeof event.commentId==='string' ? event.commentId.toUpperCase() : undefined;
        const owner=id===comment.id ? comment:comment.replies?.find(reply=>reply.id===id);
        return {...event,anchorStatus:id===undefined?'implicit':owner?'matched':'missing',
          ...(owner?{targetNodeId:owner.meta.nodeId}:{})};
      })}:{}),
      ...(comment.reactions ? {reactions:window(comment.reactions,offset,limit,({type,authorId,createdAt})=>({type,authorId,createdAt}))}:{}) },
    replies: window(comment.replies ?? [], offset, limit, reply => ({
      ...commentSummary(reply, 1000), parentCommentId: comment.id, parentNodeId: comment.meta.nodeId,
    })),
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
  const describeDrawing = ({ shape, parentShapeId, position }: LocatedShape) => ({
    nodeId: `pptx:auxiliary-master:${partPath}:shape:${shape.id}`,
    sourceAnchor: { containerId: 'pptx-package', locator: `${partPath}#shape=${shape.id}` },
    shapeId: shape.id, parentShapeId, position, type: shape.type, name: shape.name,
    bounds: shape.bounds, placeholder: shape.placeholder,
    visible: shape.hidden !== true && entry.master.headerFooter?.[String(shape.placeholder?.type)] !== false,
    ...(shape.text === undefined ? {} : excerpt(shape.text)),
  });
  const master = describeMaster(entry);
  if (options.shapeId === undefined) return { paperSize: size, master, shapes: window([...shapes(entry.master.elements)], offset, limit, describeDrawing) };
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 辅助母版形状 ID。');
  const match = locateShape(entry.master.elements,shapeId,'PPTX 辅助母版形状已失效、不存在或 ID 重复。');
  return { paperSize: size, master, shape: describeDrawing(match) };
}

function slideDesignSelection(presentation: Presentation, options: Fields, offset: number, limit: number) {
  const layoutPath = options.layoutPartPath === undefined ? undefined : identifier(options.layoutPartPath, '需要有效的 PPTX 版式部件路径。');
  const masterPath = options.masterPartPath === undefined ? undefined : identifier(options.masterPartPath, '需要有效的 PPTX 幻灯片母版部件路径。');
  const describe = (part: SlideDesign) => ({
    nodeId: `pptx:design:${part.partPath}`, id: part.id, partPath: part.partPath, name: part.name,
    type: part.type, preserve: part.preserve, background: part.background,
    theme: part.theme && {
      partPath: part.theme.partPath, name: part.theme.name, colorSchemeName: part.theme.colorSchemeName,
      ...(part.theme.family ? { family: part.theme.family } : {}),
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
    placeholderSources: shape.placeholderSources,
    ...(shape.text === undefined ? {} : excerpt(shape.text)),
  });
  const references = options.detail === true ? {
    referencedBy: window(presentation.slides.flatMap((slide, index) => {
      const ref = layout ? slide.layout : slide.master;
      return ref?.partPath === part.partPath ? [{ slideId: slide.id, page: index + 1, layoutPartPath: slide.layout?.partPath }] : [];
    }), offset, limit, ref => ref),
  } : {};
  const selected = layout ? { layout: { ...describe(layout), masterPartPath: layout.master?.partPath } }
    : { master: describe(part), layouts: window((master?.layoutPartPaths ?? []).flatMap(path => {
      const child = presentation.layouts.find(item => item.partPath === path);
      return child ? [child] : [];
    }), offset, limit, describe) };
  if (options.shapeId === undefined) return { ...selected, ...references, shapes: window(contents, offset, limit, describeShape) };
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 母版或版式形状 ID。');
  const matches = contents.filter(item => item.shape.id === shapeId);
  if (matches.length !== 1) throw new Error('PPTX 母版或版式形状已失效、不存在或 ID 重复。');
  return { ...selected, ...references, shape: describeShape(itemAt(matches, 0)) };
}


function validTextBoundary(text: string, start: number, end: number): boolean {
  return textBoundaries(text).valid(start, end);
}

function richTextSelection(body: TextBody | undefined, options: Fields, offset: number, limit: number, fonts?: Fields) {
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
    let start = itemAt(starts, paragraph);
    return (paragraphs[paragraph]?.runs ?? []).map((run, index) => {
      const range = { start, end: start + (run.text?.length ?? 0) };
      start = range.end;
      return { run, range, index, paragraph };
    });
  }
  function describe({ run, range, index, paragraph }: ReturnType<typeof runsFor>[number]) {
    const { math, ...style } = run;
    const cascade = options.detail === true && !math && !run.break ? effectivePptxRun(itemAt(paragraphs, paragraph), style, fonts) : undefined;
    return { ...style, index, paragraph, range, ...excerpt(run.text, 1000),
      ...(cascade ? { effective: cascade.values, sources: cascade.sources } : {}),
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
    const start = itemAt(starts, paragraph);
    return { offsets, paragraph, range: { start, end: start + (block.text?.length ?? 0) }, ...excerpt(block.text, 2000),
      runs: window(runsFor(paragraph), offset, limit, describe) };
  }
  return { properties: body?.properties, offsets, paragraphs: window(paragraphs, offset, limit,
    ({ text, runs: _runs, ...format }, index) => {
      const start = itemAt(starts, index);
      return { ...format, index, range: { start, end: start + (text?.length ?? 0) }, ...excerpt(text, 2000),
        runs: window(runsFor(index), 0, 100, describe) };
    }) };
}

function tableCell(shape: Shape, requested: unknown): Cell {
  const id = identifier(requested, '需要有效的单元格 ID。');
  if (shape.type !== 'table') throw new Error('请选择 PPTX 表格形状。');
  const matches = shape.rows?.flatMap(row => row.cells.filter(cell => cell.id === id));
  if (matches?.length !== 1) throw new Error('PPTX 表格单元格已失效或不存在。');
  return itemAt(matches, 0);
}

function describeCell(table: Shape, cell: Cell, identity: ReturnType<typeof tableIdentity>, detail = false) {
  const { id, row, column, rowSpan, columnSpan, horizontalMerge, verticalMerge, fill } = cell;
  const rows = table.rows ?? [];
  let top = row, left = column;
  while (top > 0 && rows[top]?.cells[left]?.verticalMerge) top--;
  while (left > 0 && rows[top]?.cells[left]?.horizontalMerge) left--;
  const owner = rows[top]?.cells[left];
  if (!owner || top + (owner.rowSpan ?? 1) <= row || left + (owner.columnSpan ?? 1) <= column) {
    throw new Error('表格合并区域缺少有效的起点。');
  }
  const covered = owner !== cell;
  return { id, cellKey: identity.key(row, column), ownerCellKey: identity.key(top, left), row, column, rowId: rows[row]?.id, columnId: table.columns?.[column]?.id,
    ...(identity.issue ? { identityIssue: identity.issue } : {}),
    rowSpan, columnSpan, horizontalMerge, verticalMerge, ownerCellId: owner.id, covered,
    ...(covered ? {} : excerpt(cell.text, detail ? 4096 : 1000)), fill,
    ...(detail ? { rowHeight: rows[row]?.height, columnWidth: table.columns?.[column]?.width,
      borders: cell.borders ?? cell.lines, marginLeft: cell.marginLeft, marginRight: cell.marginRight,
      marginTop: cell.marginTop, marginBottom: cell.marginBottom, verticalAlignment: cell.verticalAlignment,
      textDirection: cell.textDirection, textProperties: cell.textBody?.properties } : {}) };
}

// Resolve references against one live snapshot, even when the canvas is closed.
// A selection carries addresses only. Never trust supplied display text.
export function readPptxSelection(input: PptxPresentationSnapshot<Presentation>, selection: unknown) {
  assertPptxPresentationAst(input);
  const { presentation } = input;
  const anchor = record(selection);
  const unavailable = () => new Error('文档选区已失效，请重新选择');
  if (anchor.format !== 'pptx' || typeof anchor.slideId !== 'string' || !isList(anchor.shapes)
      || !anchor.shapes.length || new Set(anchor.shapes).size !== anchor.shapes.length
      || !anchor.shapes.every((id: unknown): id is string => typeof id === 'string' && !!id) || anchor.cell && anchor.range) throw unavailable();
  const pages = presentation.slides.filter(page => page.id === anchor.slideId);
  if (pages.length !== 1) throw unavailable();
  const selected = new Map<string, Shape>();
  const requested = new Set(anchor.shapes);
  for (const { shape } of shapes(itemAt(pages, 0).elements)) {
    if (!requested.has(shape.id)) continue;
    if (selected.has(shape.id)) throw unavailable();
    selected.set(shape.id, shape);
  }
  if (selected.size !== requested.size) throw unavailable();
  if (anchor.cell !== undefined) {
    const table = selected.get(itemAt(anchor.shapes, 0));
    const cells = table?.rows?.flatMap(row => row.cells).filter(cell => cell.id === anchor.cell);
    if (selected.size !== 1 || table?.type !== 'table' || cells?.length !== 1) throw unavailable();
    return itemAt(cells, 0).text ?? '';
  }
  if (anchor.range !== undefined) {
    const { shapeId, start, end } = record(anchor.range);
    const content = typeof shapeId === 'string' ? selected.get(shapeId)?.text : undefined;
    if (typeof content !== 'string' || typeof start !== 'number' || typeof end !== 'number'
        || !validTextBoundary(content, start, end)) throw unavailable();
    return content.slice(start, end);
  }
  return anchor.shapes.map(id => selected.get(id)?.text).filter(Boolean).join('\n');
}

export function selectPptxPage(presentation: Presentation, options: Fields, fallbackPage?: unknown) {
  return selectSlideByIdOrPage(presentation, options, fallbackPage);
}

export function selectSlideByIdOrPage<T extends { id: string }>(presentation: { slides: readonly T[] }, options: Fields, fallbackPage?: unknown) {
  const requestedSlideId = options.slideId === undefined ? undefined : identifier(options.slideId, '需要有效的 PPTX 幻灯片 ID。');
  let position = -1;
  if (requestedSlideId === undefined) position = integer(options.page ?? fallbackPage, 1, 'PPTX 页码必须为正整数。', 1) - 1;
  else for (let i=0; i<presentation.slides.length; i++) {
    if (itemAt(presentation.slides, i).id !== requestedSlideId) continue;
    if (position >= 0) throw new Error('PPTX 幻灯片 ID 重复，请重新选择。');
    position = i;
  }
  const slide = presentation.slides[position];
  if (!slide) throw new Error('PPTX 幻灯片已失效或不存在，请重新读取演示文稿。');
  if (options.page !== undefined && position + 1 !== options.page ||
      fallbackPage !== undefined && position + 1 !== fallbackPage) throw new Error('PPTX 页码与幻灯片 ID 不匹配。');
  return { slide, position, requestedSlideId };
}

// The authored list can include hidden slides and repeated references. The
// active playback order alone cannot describe another named show.
function customShowMembers(presentation: Presentation, value: unknown, offset: number, limit: number) {
  const id = identifier(value, '请提供放映方案的 ID。');
  const shows = presentation.customShows?.filter(item => item.id === id);
  const show = shows?.[0];
  if (!show) throw new Error('当前 PPTX 中找不到该放映方案。');
  if (shows?.length !== 1) throw new Error('当前 PPTX 中的放映方案 ID 不唯一。');
  const byId = new Map<string, number>();
  presentation.slides.forEach((slide, i) => byId.set(slide.id, byId.has(slide.id) ? -1 : i));
  return {
    customShow: { id: show.id, name: show.name, count: show.slideIds.length },
    members: window(show.slideIds, offset, limit, (slideId, index) => {
      const i = byId.get(slideId);
      const entry = { position: index + 1, slideId };
      const slide = i === undefined ? undefined : presentation.slides[i];
      if (i === undefined || !slide) return { ...entry, unresolved: true };
      return { ...entry, page: i + 1, hidden: slide.hidden === true, nodeId: 'pptx:slide:' + slide.id };
    }),
  };
}

function showDetails(presentation: Presentation, offset: number, limit: number) {
  const { slides, customShows = [], sections = [], showProperties = {} } = presentation;
  const indices = new Map(slides.map((s, i) => [s, i + 1]));
  const order = pptxShowOrder(slides, customShows, showProperties.selection ?? {});
  const membership = (item: { id: string; name: string; slideIds: readonly string[] }) => ({
    id: item.id, name: item.name, count: item.slideIds.length,
  });
  const affiliations = new Map<string, string>();
  for (const section of sections) for (const id of section.slideIds) affiliations.set(id, section.id);
  return {
    showProperties,
    sections: window(sections, offset, limit, membership),
    customShows: window(customShows, offset, limit, membership),
    showOrder: window(order, offset, limit, (s, i) => ({
      position: i + 1, slideId: s.id, page: indices.get(s), sectionId: affiliations.get(s.id), hidden: s.hidden === true,
      advanceOnClick: s.transition?.advanceOnClick !== false,
      advanceAfterMs: showProperties.useTimings === false ? undefined : s.transition?.advanceAfterMs,
    })),
  };
}

export function defaultPptxAgentScope(options: Fields = {}, fallbackPage?: unknown) {
  return fallbackPage === undefined && options.page === undefined && options.slideId === undefined ? 'overview' : 'slide';
}

export function readPptxAgentView(input: PptxPresentationSnapshot<Presentation>, selector?: unknown, fallbackPage?: unknown) {
  assertPptxPresentationAst(input);
  const ast = input;
  const { presentation } = ast;
  const options: Fields = selector === undefined ? {} : record(selector);
  const scope = options.scope ?? defaultPptxAgentScope(options, fallbackPage);
  const offset = integer(options.offset, 0, 'PPTX 查询偏移必须为非负整数。');
  const limit = Math.min(100, integer(options.limit, 24, 'PPTX 查询数量必须为正整数。', 1));
  const result = <T extends Fields>(pptx: T) => ({ kind: 'pptx.ast-selection', pptx: { scope, ...pptx } });

  if (options.customShowId !== undefined) {
    if (scope !== 'slides' || options.detail !== true || options.indexOnly === true || fallbackPage !== undefined ||
        options.page !== undefined || options.slideId !== undefined || options.shapeId !== undefined) {
      throw new TypeError('customShowId 仅用于 slides 放映方案详情，请勿指定单页或形状。');
    }
    return result(customShowMembers(presentation, options.customShowId, offset, limit));
  }
  if (scope === 'overview' || scope === 'slides') {
    return result({
      conformance: presentation.conformance, sourcePart: presentation.partPath, slideSize: presentation.slideSize,
      ...(scope === 'overview' ? {
        ...(ast.identityConflicts?.length ? { readOnly: true, identityConflicts: window(ast.identityConflicts, offset, limit, c => c) } : {}),
        masterCount: presentation.masters.length, layoutCount: presentation.layouts.length,
        ...(options.detail === true ? {
          imageSettings: imageSettings(presentation),
          customXmlMetadata: window(presentation.package?.customXml ?? [], offset, limit, item => ({
            partPath: item.partPath, role: item.role, schemaCount: item.schemas?.length ?? 0, libraryCount: item.library?.length ?? 0,
            characteristicCount: item.characteristics?.length ?? 0,
            ...(item.characteristics ? { relations: item.characteristics.slice(0, 32).map(row =>
              ['ge', 'le', 'gt', 'lt', 'eq'].includes(row.relation) ? row.relation : 'unknown') } : {}),
          })),
          extendedProperties: window(Object.keys(presentation.package?.properties?.extended ?? {}).sort(), offset, limit,
            name => ({ name, valueType: extendedType(name) })),
          customProperties: window(presentation.package?.properties?.custom ?? [], offset, limit,
          ({ name, propertyId, valueType }) => ({ name, propertyId, valueType })) } : {}),
        themeCount: presentation.themes.length, resourceCount: ast.resourcePaths.length,
        ...(presentation.printProperties ? { printProperties: presentation.printProperties } : {}),
        ...(options.detail === true ? {
          defaultTableStyleId:presentation.tableStyles?.defaultId,
          declaredConformance:presentation.declaredConformance,
          ...(presentation.recentColors ? { recentColors:window(presentation.recentColors,offset,limit,color=>color) } : {}),
        } : {}),
        ...(options.detail === true && presentation.viewProperties ? { viewProperties: {
          normalView: presentation.viewProperties.normalView, slideViewport: presentation.viewProperties.slideViewport,
          showGuides: presentation.viewProperties.showGuides, snapToGrid: presentation.viewProperties.snapToGrid,
          snapToObjects: presentation.viewProperties.snapToObjects, gridSpacing: presentation.viewProperties.gridSpacing,
          readOnlyRecommended: presentation.viewProperties.readOnlyRecommended,
          lastView: presentation.viewProperties.lastView,
          showNotesGuides: presentation.viewProperties.showNotesGuides,
          notesGuides: window(presentation.viewProperties.notesGuides, offset, limit, guide => guide),
          guides: window(presentation.viewProperties.guides, offset, limit, guide => guide),
        } } : {}),
      } : {}),
      ...(scope === 'slides' && options.detail === true ? showDetails(presentation, offset, limit) : {}),
      slides: window(presentation.slides, offset, limit, scope === 'slides' && options.indexOnly === true ? slideIndexEntry : slideSummary),
    });
  }
  if (scope === 'search') {
    const query = options.query;
    if (typeof query !== 'string' || !query.trim() || query.length > 512) throw new TypeError('请输入 1 至 512 个字符的搜索词。');
    const page = options.page ?? fallbackPage;
    const selectedPage = page === undefined ? undefined : integer(page, 1, '页码无效。', 1);
    if (selectedPage !== undefined && (selectedPage > presentation.slides.length ||
        fallbackPage !== undefined && selectedPage !== fallbackPage)) throw new RangeError('搜索页码越界或不匹配。');
    const items: { target: string; paragraph?: number; cell?: string; name: string; shape: string; inherited: boolean;
      slideId?: string; nodeId?: string; page: number; slide: string; offset: number; length: number; excerpt: string }[] = [];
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
  if (!['region', 'quality', 'styles', 'capabilities', 'template', 'slide', 'shape', 'text', 'math', 'table', 'chart', 'notes', 'timing', 'playback', 'comments', 'model3d', 'diagram'].includes(String(scope))) {
    throw new TypeError('不支持的 PPTX AST 查询范围。');
  }
  const { slide, position, requestedSlideId } = selectPptxPage(presentation, options, fallbackPage);
  if (scope === 'region') {
    if (typeof options.snapshot !== 'string' || !options.snapshot) throw new Error('请先读取页面并传入对应的快照 snapshot。');
    if (requestedSlideId === undefined && options.page === undefined && fallbackPage === undefined) throw new Error('请指定反查页码或幻灯片 ID。');
    return { kind:'pptx.ast-selection', pptx:{ scope:'region' as const,
      ...inspectPptxRegion(slide, presentation.slideSize, options.region, offset, limit) } };
  }
  if (scope === 'styles') return result(inspectTextStyles(presentation, position, offset, limit));
  if (scope === 'quality') return result(inspectPptxQuality(presentation, ast.resourcePaths, position, offset, limit, options.issueKind));
  const info = slideSummary(slide, position);
  if (scope === 'playback') {
    if (typeof options.snapshot !== 'string' || !options.snapshot)
      throw new TypeError('查询放映状态前，请提供本次读取的文稿快照。');
    const { items, ...clock } = playbackVisibility(slide, options, presentation.showProperties?.showAnimation !== false);
    return result({ slide: info, basis: 'playback-events', ...clock,
      shapes: window(items, offset, limit, item => item) });
  }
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
    let byId: Map<string, Shape> | undefined;
    return result({ slide: info, models: window(matches, offset, limit, model => {
      const visible = model.drawingId && (byId ??= modelDrawings(slide.elements)).get(model.drawingId);
      const fallback = visible && visible.type === 'image' ? visible : undefined;
      return { ...model, geometry: 'preserve-only', ...staticModelPreview(model, fallback?.resourceId),
        fallback: fallback && { shapeId: fallback.id, bounds: fallback.bounds, rotation: fallback.rotation, resourceId: fallback.resourceId,
          crop: fallback.crop, editsAffectModelData: false }, placement: model.pairedDrawing && fallback ? 'paired-frame' : 'preserve-only' };
    }) });
  }
  if (scope === 'comments') return result({ slide: info, ...commentSelection(slide, options, offset, limit) });
  if (scope === 'notes') {
    const lines = (slide.notes?.text ?? '').split('\n');
    return result({ slide: info, notes: { sourcePart: slide.notes?.partPath,
      ...(slide.notes?.bodyIssue ? { bodyIssue: slide.notes.bodyIssue } : {}), lines: window(lines, offset, limit, line => excerpt(line, 2000)) } });
  }
  if (scope === 'timing') {
    const nodes = options.detail === true || typeof options.query === 'string'
      ? window(pptxTimingRecords(slide, options.query), offset, limit, node => node) : undefined;
    const previous = presentation.slides[position - 1];
    const playback = nodes && slide.transition
      ? pptxTransitionPlayback(slide.transition, slide.transitionFallback, slide.elements, previous?.elements) : undefined;
    const recording = nodes && slide.showRecording;
    return result({ slide: info, transition: slide.transition,
      ...(recording ? {showRecording:{
        slideId:slide.id,sourcePart:slide.partPath,laserColor:presentation.showProperties?.laserColor,ambiguous:recording.ambiguous,
        points:window(recording.points,offset,limit,item=>item),
        events:window(recording.events,offset,limit,item=>item),
      }} : {}),
      ...(playback ? { transitionPlayback: {
        writable: editablePptxExtensionTransition(slide.transition) || PPTX_STANDARD_TRANSITION_TYPES.includes(String(slide.transition?.type)),
        type: playback.type, mode: playback.mode, reason: playback.reason, durationMs: pptxTransitionDuration(playback.transition),
        previousSlideId: previous?.id, matches: window<Fields, Fields>(playback.matches, offset, limit, item => item),
      } } : {}),
      ...(slide.transition ? { effectiveDurationMs: pptxTransitionDuration(slide.transition) } : {}),
      ...(slide.transitionFallback ? { transitionFallback: slide.transitionFallback } : {}),
      ...(nodes ? { nodes, playbackEffects: window(slide.animations ?? [], offset, limit, item => ({
        id: item.id, playback: pptxEffectPlayback(item), nativePreset: item.preset, nativeSubtype: item.presetSubtype,
        ...(item.timingOnly && !item.color ? {timingOnly:true} : {}),
      })), advance:pptxAdvanceSettings(slide.transition ?? {},presentation.showProperties?.useTimings !== false),
        schedule:window(pptxSlideSchedule(slide,presentation.showProperties?.showAnimation !== false),offset,limit,item=>item) } : {}),
      timing: window(slide.timingNodeIds ?? [], offset, limit, id => ({ id })),
      animations: window(slide.animations ?? [], offset, limit, item => item) });
  }
  if (scope === 'slide') {
    const reading = options.detail === true ? pptxReadingOrder(slide.elements) : undefined;
    const title = reading?.find(item => item.role === 'title' && item.order !== undefined);
    const deletion = options.detail === true ? pptxSlideRemoval(presentation, slide) : undefined;
    return result({
      slide: info,
      ...(reading ? { readingOrder: {
        basis: 'slide-tree', scope: 'slide-objects', hidden: slide.hidden === true,
        ...(title ? { title: excerpt(title.text) } : info.name ? { title: excerpt(info.name) } : {}),
        ...window(reading, offset, limit, ({text, alternative, ...item}) => ({
          ...item, ...(item.order ? excerpt(text) : {}), ...(alternative ? { alternative: excerpt(alternative) } : {}),
        })),
      } } : {}),
      ...(deletion ? { deletion: { allowed: deletion.allowed, blocked: deletion.blocked.length,
        ...(deletion.range ? { range: deletion.range } : {}),
        impacts: window(deletion.impacts, offset, limit, item => item) } } : {}),
      shapes: window([...shapes(slide.elements)], offset, limit, located => shapeSummary(slide, located)),
      inheritedShapeCount: slide.inheritedElements?.length ?? 0,
    });
  }
  const shapeId = identifier(options.shapeId, '需要有效的 PPTX 形状 ID。');
  const located = locateShape(slide.elements, shapeId);
  if (options.groupPath !== undefined && (!isList(options.groupPath)
    || options.groupPath.length !== located.groupPath.length
    || options.groupPath.some((id, i) => id !== located.groupPath[i]))) {
    throw new Error('PPTX 形状的组合路径不匹配，请重新读取幻灯片。');
  }
  const shape = located.shape;
  const grid = shape.type === 'table' && ['text', 'table', 'capabilities'].includes(String(scope)) ? tableIdentity(slide.id, shape) : undefined;
  const cellId = grid && isCellKey(options.cellId) ? grid.resolve(options.cellId) : options.cellId;
  const target = shapeSummary(slide, located, scope !== 'text' || options.range === undefined);
  if (scope === 'capabilities') {
    if (options.plotIndex !== undefined) integer(options.plotIndex, 0, '图表绘图区序号必须为非负整数。');
    if (options.seriesIndex !== undefined) integer(options.seriesIndex, 0, '图表系列序号必须为非负整数。');
    if (options.pointIndex !== undefined) integer(options.pointIndex, 0, '图表数据点序号必须为非负整数。');
    const cell = options.cellId === undefined ? undefined : tableCell(shape, cellId);
    const parents = capabilityParents(slide.elements, located.groupPath);
    return result({ slide: info, shape: target,
      capabilities: objectCapabilities(presentation, shape, options, ast.signatureRemoval === true, cell, parents, slide.models3d) });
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
      ...(diagram.extensionProperties ? {extensionProperties: diagram.extensionProperties} : {}),
      styleName: diagram.styleName, colorName: diagram.colorName,
      nodes: window(nodes, offset, limit, ({ text, ...node }) => ({ ...node, ...excerpt(text, 4096), hierarchy: hierarchy.get(node.id) })),
      ...(options.detail === true ? { connections: window(edges, offset, limit, edge => edge) } : {}),
    });
  }
  if (scope === 'math') return result({ slide: info, shape: target, ...selectPptxOfficeMath(shape.textBody, options, offset, limit) });
  if (scope === 'text') {
    const cell = options.cellId === undefined ? undefined : tableCell(shape, cellId);
    if (cell?.horizontalMerge || cell?.verticalMerge) throw new Error('请使用表格合并起点的单元格 ID。');
    return result({ slide: info, shape: target, ...(cell && grid ? { cellId: cell.id, cellKey: grid.key(cell.row, cell.column) } : {}),
      ...(options.detail === true && shape.placeholderSources ? { placeholderSources: shape.placeholderSources } : {}),
      ...richTextSelection(cell ? cell.textBody : shape.textBody, options, offset, limit, slide.theme?.fonts) });
  }
  if (scope === 'table') {
    if (shape.type !== 'table' || !grid) throw new Error('请选择 PPTX 表格形状。');
    const rows = shape.rows ?? [];
    if (options.cellId !== undefined) {
      const cell = tableCell(shape, cellId);
      const resultCell = describeCell(shape, cell, grid, true);
      if (options.detail !== true || cell.horizontalMerge || cell.verticalMerge) return result({ slide:info, shape:target, cell:resultCell });
      const appearance = resolvePptxTable(presentation, slide, shape);
      const edges: Fields[] = [];
      const endRow = cell.row + (cell.rowSpan ?? 1), endColumn = cell.column + (cell.columnSpan ?? 1);
      let total = 0;
      appearance.visitEdges((position, line, segment) => {
        const [axis,r,c] = segment.split(':');
        const i = Number(r), j = Number(c);
        if (!(axis === 'h' ? (i === cell.row || i === endRow) && j >= cell.column && j < endColumn :
          axis === 'v' ? (j === cell.column || j === endColumn) && i >= cell.row && i < endRow :
          i === cell.row && j === cell.column && line)) return;
        total++;
        if (edges.length < 128) edges.push({ segment, line, coordinates:position() });
      });
      return result({ slide:info, shape:target, cell:resultCell,
        effective:{ ...appearance.cellAppearance(cell.row,cell.column), units:'table-local-EMU',
          edges, total, truncated:total > edges.length } });
    }
    const cells = rows.flatMap(row => row.cells);
    const catalog = presentation.tableStyles;
    const palette = catalog?.themes[slide.tableStyleThemeKey ?? slide.theme?.partPath ?? 'default'] ?? catalog?.themes.default;
    const styleId = typeof shape.styleId === 'string' ? shape.styleId : catalog?.defaultId;
    return result({ slide: info, shape: target, rows: rows.length, columns: shape.columns?.length ?? 0,
      ...(grid?.issue ? { identityIssue: grid.issue } : {}),
      appearance: {
        styleId, style:shape.inlineTableStyle ?? (styleId ? palette?.[styleId.toUpperCase()] : undefined),
        fill:shape.tableFill, effects:shape.tableEffects, rightToLeft:shape.rightToLeft,
        firstRow:shape.firstRow, lastRow:shape.lastRow, firstColumn:shape.firstColumn, lastColumn:shape.lastColumn,
        bandedRows:shape.bandedRows, bandedColumns:shape.bandedColumns,
      },
      cells: window(cells, offset, limit, cell => describeCell(shape, cell, grid)) });
  }
  if (scope === 'chart') {
    if (shape.type !== 'chart') throw new Error('请选择 PPTX 图表形状。');
    const index = integer(options.seriesIndex, 0, '图表系列序号必须为非负整数。');
    const cacheLevel = integer(options.cacheLevel, 0, '图表缓存层级必须为非负整数。');
    const plots = shape.plots ?? [];
    const plotIndex = integer(options.plotIndex,0,'图表绘图区序号必须为非负整数。');
    if (plotIndex >= Math.max(1,plots.length)) throw new Error('图表绘图区不存在。');
    const selected = plots[plotIndex]?.series ?? shape.series;
    const series = selected?.[index];
    if (!series) throw new Error('PPTX 图表系列已失效或不存在。');
    const lookup = (name: string, reference: string) => {
      const book = shape.workbookAst;
      const sheet = book?.sheets.find(item => item.name.toLowerCase() === name.toLowerCase());
      if (!book || !sheet || !Object.hasOwn(sheet.cells, reference)) return;
      const cell = sheet.cells[reference];
      if (!cell) return;
      return { sheet: sheet.name, reference, value: cell.value, formula: cell.formula,
        writable: !sheet.protected && !book.signed && !cell.formula };
    };
    let sourceCell: { sheet: string; reference: string; value: string | number | undefined; formula: boolean; writable: boolean } | undefined;
    if (options.address !== undefined) {
      const address = options.address;
      if (typeof address !== 'string' || address.length > 447) throw new TypeError('需要本地工作表名称和单元格地址。');
      const split = address.lastIndexOf('!');
      const sheetName = address.slice(0, split).replace(/^'|'$/gu, '').replaceAll("''", "'").toLowerCase();
      const cellAddress = address.slice(split + 1);
      if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}$/iu.test(cellAddress)) throw new Error('PPTX 图表源单元格地址无效。');
      const reference = cellAddress.replaceAll('$', '').toUpperCase();
      sourceCell = lookup(sheetName, reference);
      if (split < 1 || !sourceCell) {
        throw new Error('PPTX 图表源单元格不存在或无法访问。');
      }
    }
    const appearance = shape.chartAppearance;
    const appearanceSeries = appearance?.series.find(item => item.index === series.index);
    const fill = appearanceSeries?.fillPaint ?? shape.seriesPaints?.[String(series.index)];
    const requested = options.pointIndex === undefined ? undefined : integer(options.pointIndex,0,'图表数据点索引必须为非负整数。');
    const numericCache = series.sources?.values?.cache;
    const explicitIndices = appearanceSeries?.indices ?? numericCache?.levels[0]?.map(point => point.index);
    // A padded series already has one slot per native index, including missing points.
    // Compact caches still need their explicit positions to locate the workbook cell.
    const positions = explicitIndices && numericCache?.count === series.values?.length
      && explicitIndices.length < (series.values?.length ?? 0) ? undefined : explicitIndices;
    const position = requested === undefined ? offset : positions?.indexOf(requested) ?? requested;
    if (requested !== undefined && (position < 0 || position >= Math.max(series.categories?.length ?? 0,series.values?.length ?? 0))) {
      throw new Error('原生图表数据点不存在。');
    }
    const details = chartSeries(series, position, requested === undefined ? limit : 1, cacheLevel, positions);
    // A sparse cache's native point index is the range offset, not its
    // compacted position in the list of rendered points.
    const address = requested !== undefined && typeof series.valueFormula === 'string'
      ? sheetSeriesCell(sheetRange(series.valueFormula), requested) : undefined;
    const pointCell = address && lookup(address.sheet, address.reference);
    const inverse = requested !== undefined && Number(series.values?.[position]) < 0 ? appearanceSeries?.negativePaint : undefined;
    sourceCell ??= pointCell;
    return result({ slide: info, shape: target, chart: { type: shape.chartType, title: shape.title, titleFormula: shape.titleFormula, source: shape.sourceWorkbook,
      ...chartSharing(presentation, shape), ...(sourceCell ? { sourceCell } : {}),
      ...(pointCell ? { pointSource: { ...pointCell, matchesCache: pointCell.value === series.values?.[position]
        || (!pointCell.formula && pointCell.value === undefined && series.values?.[position] === '') } } : {}),
      canChangeChartType: shape.canChangeChartType,
      ...(presentation.chartTrackingRefBased!==undefined ? {trackingRefBased:presentation.chartTrackingRefBased} : {}),
      ...(shape.stylePart ? {stylePart:shape.stylePart} : {}),
      ...(shape.colorStyle ? {colorStyle:shape.colorStyle} : {}),
      ...(shape.chartFields ? { chartFields: window(shape.chartFields.filter(item=>item.seriesIndex===undefined ||
        item.seriesIndex===series.index),offset,limit,item=>item.levels ? {...item,levels:item.levels.slice(0,10).map(level=>level.slice(0,64))}:item) } : {}),
      ...((appearance ?? shape.seriesFilter)?.filterIssue ? { filterIssue:(appearance ?? shape.seriesFilter)?.filterIssue } : {}),
      axes: shape.axes?.slice(0,64), plotIndex, plotAxisIds: shape.plotAxisIds,
      axisIds: inspectChartAxisIds(shape),
      styleAccess: { min: 1, max: 48, writable: appearance?.canSetStyle === true,
        ...(appearance?.alternateStyle ?? { source: appearance?.style === undefined ? 'unspecified'
          : validChartStyle(appearance.style) ? 'standard' : 'out-of-range' }) },
      plots:plots.slice(0,64).map(p=>({type:p.type,axisIds:p.axisIds,...(p.editableValues ? {editableValues:true} : {}),seriesIndices:p.series.slice(0,256).map(s=>s.index)})),
      seriesCount: selected?.length ?? 0, series: { ...details,
        ...(fill ? { paint:fill } : {}),
        ...(requested === undefined ? {} : { selectedPoint:{ ...details.points.items[0], index:requested,
          color:appearanceSeries?.pointColors?.[requested] ?? appearanceSeries?.pointPaints?.[requested]?.color
            ?? inverse?.color ?? appearanceSeries?.fillColor ?? fill?.color,
          ...(appearanceSeries?.pointPaints?.[requested] || !appearanceSeries?.pointColors?.[requested] && (inverse ?? fill) ?
            { paint:appearanceSeries?.pointPaints?.[requested] ?? inverse ?? fill } : {}),
          ...(appearanceSeries?.marker || appearanceSeries?.pointMarkers?.[requested] ? {
            marker: { ...appearanceSeries?.marker, ...appearanceSeries?.pointMarkers?.[requested] },
            markerSource: appearanceSeries?.pointMarkers?.[requested] ? 'point' : 'series',
          } : {}),
          label:appearanceSeries?.points.find(p=>p.index===requested) } }),
        hidden:(appearance ?? shape.seriesFilter)?.hiddenSeries?.includes(Number(series.index)) ?? false,
        marker: appearanceSeries?.marker, labels: appearanceSeries?.labels,
        ...(appearanceSeries?.smooth !== undefined ? { smooth: appearanceSeries.smooth } : {}),
        trend: appearanceSeries?.trend, errors: appearanceSeries?.errors,
        ...(appearanceSeries?.points.length ? { pointLabels: window(appearanceSeries.points, offset, limit, value => value) } : {}),
      },
      ...(appearance ? { appearance: {
        ...(appearance.smooth !== undefined ? { smooth: appearance.smooth } : {}),
        plot: appearance.plot, valueAxisId: appearance.valueAxisId, scale: appearance.scale, logScaleAllowed: appearance.logScaleAllowed,
        minorGridlines: appearance.minorGridlines, dataTable: appearance.dataTable, layout: appearance.layout, style: appearance.style,
        hiddenDataTable: appearance.hiddenDataTable, majorHorizontal: appearance.majorHorizontal, majorVertical: appearance.majorVertical,
        minorVertical: appearance.minorVertical, hideCategory: appearance.hideCategory, hideValue: appearance.hideValue,
        titleEditable: appearance.titleEditable, titleOverlay: appearance.titleOverlay, dropLines: appearance.dropLines, hiLowLines: appearance.hiLowLines,
        areaPaint: appearance.areaPaint, plotPaint: appearance.plotPaint,
        barGap: appearance.barGap, areaColor: appearance.areaColor, plotColor: appearance.plotColor,
        titleLayout:appearance.titleLayout, axisTitles: appearance.axisTitles, axisTitleTargets: appearance.axisTitleTargets, legend: appearance.legend, labels: appearance.labels,
      } } : {}),
    } });
  }
  return result({ slide: info, shape: { ...target,
    rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
    locks: shape.locks, placeholder: shape.placeholder, placeholderSources: shape.placeholderSources, fill: shape.fill,
    ...(options.detail === true && shape.styleInheritance ? { hasThemeStyle:true } : {}),
    ...(options.detail === true && shape.line ? { line:shape.line } : {}),
    ...(options.detail === true && shape.effects ? { effects:window(shape.effects,offset,limit,effect=>effect) } : {}),
    ...(options.detail === true || options.pathIndex !== undefined ? { geometry: shapeGeometrySelection(shape, options, offset, limit) } : {}),
    ...(options.detail === true && shape.appearance3d ? { appearance3d: shape.appearance3d } : {}),
    resourceId: shape.resourceId, relationshipId: shape.relationshipId, partPath: shape.partPath,
    ...(shape.clickAction ? { clickAction: shape.clickAction } : {}),
    ...(shape.hoverAction ? { hoverAction: shape.hoverAction } : {}),
    ...(shape.type === 'image' ? { pictureSources: shape.pictureSources, crop: shape.crop, fillMode: shape.fillMode, tile: shape.tile,
      transparency: shape.transparency,
      pictureEffects: shape.pictureEffects && window(shape.pictureEffects, offset, limit, effect => effect),
      ...(options.detail === true ? { imageSettings: imageSettings(presentation, shape),
        ...(shape.pictureAttribution ? { pictureAttribution: shape.pictureAttribution } : {}) } : {}),
      naturalSize: shape.naturalSize, title: shape.title, description: shape.description } : {}),
    media: mediaSummary(shape, offset, limit), embeddedObject: attachmentSummary(shape, options.detail === true, offset, limit),
    ...(shape.graphicPicture ? { graphicPicture: shape.graphicPicture } : {}),
    ...(shape.drawingExtensions ? { drawingExtensions: window(shape.drawingExtensions,offset,limit,item=>drawingReferences(slide.elements,item)) } : {}),
    ...(shape.designMetadata ? {designMetadata:{...shape.designMetadata,
      ...(shape.designMetadata.tags?{tags:window(shape.designMetadata.tags,offset,limit,tag=>tag)}:{})}} : {}),
    ...(shape.zoom ? projectZoom(shape.zoom,presentation) : {}),
    ...(shape.officeAddIn ? {officeAddIn:shape.officeAddIn} : {}),
    ...(shape.modificationId === undefined ? {} : { modificationId: shape.modificationId }),
    ...(shape.drawingCreationId ? { drawingCreationId: shape.drawingCreationId } : {}),
    ...(shape.contentPart ? { contentPart: shape.contentPart } : {}),
    ...(shape.type === 'ink' && shape.ink ? { ink: inkSummary(shape, offset, limit) } : {}),
    startConnection: shape.startConnection, endConnection: shape.endConnection,
    childCount: shape.children?.length ?? 0, paragraphCount: shape.textBody?.paragraphs.length ?? 0,
  } });
}

function imageSettings(presentation: Presentation, shape?: Fields) {
  const { autoCompressPictures, defaultImageDpi, discardImageEditData } = presentation.properties ?? {};
  const settings = { autoCompressPictures, defaultImageDpi, discardImageEditData };
  if (!shape) return settings;
  const { useLocalDpi, sourceDpi, compressionState } = shape;
  const fromDocument = autoCompressPictures && useLocalDpi === false && defaultImageDpi !== undefined;
  return { ...settings, useLocalDpi, sourceDpi, compressionState,
    compressionSource: fromDocument ? 'document' : useLocalDpi || compressionState ? 'local' : 'source',
    ...(fromDocument ? { compressionDpi: defaultImageDpi } : {}) };
}
