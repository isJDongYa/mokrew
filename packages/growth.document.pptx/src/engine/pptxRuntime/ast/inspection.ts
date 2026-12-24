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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { modelPerspective } from './model3d.js';
import { chartTypes } from './chartSpecification.js';
import { inspectChartAxisIds } from './chartAxisIds.js';
import { effectivePptxRun } from './textCascade.js';
import { pptxLayoutBindings, type PptxPlaceholder } from './placeholder.js';
import type { Shape, Slide, Presentation } from './agentView.js';

type CapabilityQuery = {
  plotIndex: number | undefined; seriesIndex: number | undefined; pointIndex: number | undefined; nodeId: string | undefined;
};
type Fonts = Readonly<Record<string, string | undefined>>;
type Target =
  | { plotIndex: number; seriesIndex: number | undefined; valuesOnly: true }
  | { seriesIndex: number | undefined; pointIndex: number | undefined }
  | { host: string; extension: string; operation: string }
  | { aspect: 'modelCamera'; fieldOfView: ReturnType<typeof modelPerspective>; preview: 'preserve-static' }
  | { cellId: string }
  | { rowId: string }
  | { nodeIds: readonly string[] };
type Cell = import('../presentationTypes.js').PresentationCell;
const strings = (value: unknown) => typeof value === 'string' && value ? value : undefined;
const known = new Set(['shape', 'image', 'table', 'chart', 'group', 'connector', 'diagram', 'ink', 'video', 'audio']);

function chartCapabilities(shape: Shape, options: CapabilityQuery, blocked: string | undefined,
  offer: (name: string, reason?: string, target?: Target) => void) {
  const appearance = shape.chartAppearance;
  const multiple = isList(shape.plots) && shape.plots.length > 1;
  const reason = multiple ? 'multiple-plots' : !appearance ? 'unsupported-plot' : undefined;
  const plotIndex = Number(options.plotIndex ?? 0);
  const plot = shape.plots?.[plotIndex];
  if (options.plotIndex !== undefined && !plot && (multiple || plotIndex!==0)) throw new Error('图表绘图区不存在。');
  const series = (plot?.series ?? shape.series)?.[Number(options.seriesIndex ?? 0)];
  if (!series && (options.seriesIndex !== undefined || options.pointIndex !== undefined)) throw new Error('图表系列不存在。');
  const native = appearance?.series.find(s => s.index === series?.index);
  const { pointIndex } = options;
  const target = { seriesIndex: series?.index, pointIndex };
  const workbook = shape.workbookAst;
  const dataReason = multiple ? 'multiple-plots' : !workbook ? 'no-local-workbook' : workbook.signed ? 'signed-workbook' : undefined;
  const convertible = !!shape.canChangeChartType && !appearance?.hiddenSeries?.length && !reason && !blocked;
  const family = multiple ? 'combination' : shape.chartType === 'bar' && shape.direction !== 'bar' ? 'column' : shape.chartType;
  const formats = ['column', ...chartTypes, 'combination'].map(type => ({
    type, read:true, desktopPreview:true, create:type !== 'combination',
    convertFromSelection: convertible && type !== family && ['column','line'].includes(type),
    nativeDataEdit:type === family && shape.editableData === true && !blocked,
  }));
  const chart = { family, formats, type: shape.chartType, plot: appearance?.plot, source: shape.sourceWorkbook?.kind,
    embeddedWorkbook: !!workbook, seriesIndex: series?.index, seriesPosition: options.seriesIndex ?? 0,
    pointIndex: options.pointIndex, canAddSeries: appearance?.canAddSeries === true };
  if (plot?.editableValues) offer('setChartData',undefined,{plotIndex,seriesIndex:series?.index,valuesOnly:true});
  else offer('setChartData', multiple ? 'multiple-plots' : shape.editableData !== true ? dataReason ?? 'unsupported-source' : undefined);
  if (workbook) offer('setEmbeddedWorkbookCells', dataReason ?? (shape.editableData === true ? undefined : 'unsupported-source'));
  offer('setChartElementFill', reason ?? (appearance?.plot !== 'column' ? 'column-only' : !native ? 'missing-series'
    : options.pointIndex !== undefined && !native.indices.includes(Number(options.pointIndex)) ? 'missing-point' : undefined), target);
  offer('setChartSeriesFilter', (appearance ?? shape.seriesFilter)?.canFilterSeries ? undefined : 'unsupported-series-filter');
  offer('setChartExtension', shape.chartFields?.length && !multiple ? undefined : 'no-chart-extension');
  offer('setChartType', reason ?? (!shape.canChangeChartType || appearance?.hiddenSeries?.length ? 'non-convertible' : undefined));
  const ids = inspectChartAxisIds(shape);
  offer('repairChartAxisIds', ids.repairable ? undefined : ids.invalid.length ? 'ambiguous-axis-references' : 'no-invalid-axis-ids');
  offer('setChartStyle', reason ?? (appearance?.canSetStyle ? undefined : 'alternate-style-definition'));
  offer('setChartTitle', reason ?? (appearance?.titleEditable === false ? 'linked-or-complex-title' : undefined));
  offer('addChartSeries', dataReason ?? (appearance?.canAddSeries ? undefined : 'unsupported-series-layout'));
  return chart;
}

// Candidates describe the selected AST node, not permission to write. The
// service checks mode, revision and modification credentials on every preflight.
export function objectCapabilities(presentation: Presentation, shape: Shape, options: CapabilityQuery, unsigned: boolean,
  cell?: Cell, ancestors: readonly Shape[] = [], model?: Slide['models3d']) {
  const drawing = model?.find(item => item.drawingId === shape.id);
  const properties = presentation.package?.properties?.custom;
  const final = properties?.some(p => p.name === '_MarkAsFinal' && p.value === true);
  const signed = !unsigned && !!presentation.package?.specialParts?.signatures?.length;
  const locks = new Set<string>();
  for (const item of [shape, ...ancestors]) {
    if (!item.locks) continue;
    for (const [name, enabled] of Object.entries(item.locks)) {
      if (enabled === true) locks.add(name);
    }
  }
  const blocked = signed ? 'signed' : final ? 'marked-final' : locks.has('noSelect') ? 'noSelect' : undefined;
  const object = shape.embeddedObject;
  const workbookValues = shape.type === 'embedded-object' && !!object && 'editableWorkbook' in object && !!object.editableWorkbook;
  const attachment = shape.type === 'embedded-object' && !!shape.embeddedObject;
  const possible = known.has(shape.type) || workbookValues;
  const operations: { command: string; status: 'blocked' | 'candidate'; reason?: string; target?: Target }[] = [];
  function offer(name: string, reason?: string, target?: Target) {
    const restriction = blocked || reason;
    operations.push({ command: 'presentation.' + name, status: restriction ? 'blocked' : 'candidate', ...optionalField('reason', restriction), ...optionalField('target', target) });
  }
  const lock = (name: string) => locks.has(name) ? name : undefined;
  const transformRestriction = !shape.bounds ? 'missing-bounds'
    : lock('noMove') && lock('noResize') && lock('noRot') ? 'transform-locked' : undefined;
  if (possible && !workbookValues) {
    offer('setShapeTransform', transformRestriction);
    offer('setShapeName');
  }
  // The frame can be positioned without granting access to its payload.
  const frameRestriction = blocked || transformRestriction;
  const placement = attachment ? {
    command: 'presentation.setShapeTransform', status: frameRestriction ? 'blocked' : 'candidate',
    reason: frameRestriction, noMove: locks.has('noMove'), noResize: locks.has('noResize'), noRot: locks.has('noRot'),
  } : undefined;
  if (drawing?.pairedDrawing && drawing.embeddedAnimation)
    offer('setDrawingExtension',lock('noSelect'),{ host:'embedAnim',extension:'animPr',operation:'remove' });
  if (shape.designMetadata) offer('setSlideMetadata',shape.designMetadata.ambiguous?'ambiguous-design':lock('noSelect'));
  for (const { summary } of shape.drawingExtensions ?? []) {
    if (summary.deprecatedId) offer('setDrawingExtension',lock('noChangeShapeType'),
      {host:summary.host,extension:'legacySignatureId',operation:'remove'});
    const operation = 'removable' in summary && summary.removable ? 'remove' :
      'canToggle' in summary && summary.canToggle && 'visible' in summary ? summary.visible ? 'hide' : 'show' : undefined;
    if (operation) offer('setDrawingExtension',lock('noChangeShapeType'),{ host:summary.host, extension:summary.kind, operation });
  }
  if (shape.type === 'shape' && shape.geometry) offer('setShapePreset', lock('noChangeShapeType'));
  if (shape.type === 'image' && shape.geometry) offer('setShapePreset', lock('noChangeShapeType') || lock('noCrop'));
  if (shape.type === 'shape' && shape.textBody) offer('setShapeText', lock('noTextEdit'));
  if (drawing) offer('setObject3d',modelPerspective(drawing) === undefined ? 'no-embedded-perspective-model' : lock('noRot'),
    { aspect:'modelCamera', fieldOfView:modelPerspective(drawing), preview:'preserve-static' });
  if (shape.type === 'table') {
    const reason = cell?.horizontalMerge || cell?.verticalMerge ? 'merged-cell-use-owner' : lock('noTextEdit');
    offer('setTableCellText', reason, cell ? { cellId: cell.id } : undefined);
    offer('setTableCellPaint', cell?.horizontalMerge || cell?.verticalMerge ? 'merged-cell-use-owner' : lock('noSelect'),
      cell ? { cellId: cell.id } : undefined);
    offer('setShapeEffect', shape.tableEffectGraph ? 'unsupported-effects' : lock('noSelect'));
    offer('setTableColumnWidth', lock('noResize'));
    offer('setTableRowHeight', lock('noResize'));
    const row = typeof cell?.row === 'number' ? shape.rows?.[cell.row] : undefined;
    const rowReason = row?.cells.some(item => item.verticalMerge || (item.rowSpan ?? 1) > 1)
      ? 'vertically-merged-row' : lock('noTextEdit');
    offer('moveTableRow', rowReason, row ? { rowId: row.id } : undefined);
    offer('duplicateTableRow', rowReason || lock('noResize'), row ? { rowId: row.id } : undefined);
  }
  if (shape.type === 'image') {
    offer('replaceImage', lock('noChangePicture'));
    offer('setImageCrop', lock('noCrop'));
    offer('setPictureEffect', shape.canEditPictureEffects === false ? 'unsupported-effects' : undefined);
  }
  if (workbookValues) offer('setEmbeddedWorkbookCells', lock('noSelect'));
  if (shape.type === 'audio' || shape.type === 'video') {
    offer('setMediaPlayback');
    // Trimming changes timing metadata only. It can be saved without
    // following the link or claiming that the external file is playable.
    offer('setMediaTrim');
    offer(shape.type === 'audio' ? 'replaceAudio' : 'replaceVideo');
  }
  if (shape.type === 'diagram') {
    offer('setDiagramNodeText', !shape.diagram ? 'missing-diagram' : shape.diagram.readOnlyReason);
    offer('insertDiagramNode', shape.diagram?.canInsert ? undefined : 'unsupported-diagram-layout');
    const nodes=shape.diagram?.nodes.filter(n=>n.editable && n.picture && (!options.nodeId || n.id===options.nodeId));
    if(nodes?.length) offer('replaceImage',lock('noChangePicture'),{nodeIds:nodes.map(n=>n.id)});
  }
  let chart: ReturnType<typeof chartCapabilities> | undefined;
  if (shape.type === 'chart') {
    chart = chartCapabilities(shape, options, blocked, offer);
  } else if (options.seriesIndex !== undefined || options.pointIndex !== undefined) {
    throw new Error('系列和数据点需要选择图表对象。');
  }
  const linked = !!shape.externalSource || attachment && !!object && 'externalTarget' in object && !!object.externalTarget;
  const preview = drawing || attachment && shape.embeddedObject?.fallback ? 'fallback-picture'
    : !possible ? 'unverified' : linked ? 'external-dependency' : attachment ? 'unverified' : 'projection';
  return {
    readable: true, preview, ...(placement ? { placement } : {}),
    ...(drawing ? { model: { drawingId: drawing.primaryDrawingId, geometry: 'preserve-only',
      placement: drawing.pairedDrawing ? 'paired-frame' : 'preserve-only', imageEdits: 'fallback-only' } } : {}),
    ...(linked ? { external: { fetched: false, playback: 'unverified',
      ...(shape.type === 'video' || shape.type === 'audio' ? { trim: 'metadata-only' } : {}) } } : {}),
    editing: !possible ? 'preserve-only' : blocked ? 'blocked' : 'partial',
    reason: !possible ? 'unsupported-object' : blocked, restrictions: [...locks], operations, chart,
    next: signed ? 'remove-signatures-explicitly' : final ? 'resume-editing' : !possible ? 'preserve-original'
      : blocked ? 'inspect-locks' : workbookValues ? 'inspect-workbook-cells' : drawing ? 'inspect-model3d' : linked ? 'check-local-source' : 'preflight-command', requiresPreflight: true,
  };
}


type TemplateShape = Pick<Shape, 'type' | 'id' | 'bounds' | 'text'> & Partial<Pick<Shape, 'placeholder' | 'placeholderSources' | 'locks'>>;
type TemplateSlide = {id:string; elements: readonly TemplateShape[]; layout?: {partPath?: string}};
type TemplatePresentation = {
  slides: readonly {id:string}[];
  sections?: readonly {id:string; slideIds: readonly string[]}[];
  layouts: readonly {partPath:string; type?:string; name?:string; master?:{partPath?:string};
    effectiveElements?: readonly TemplateShape[]; elements: readonly TemplateShape[]}[];
};
function slot(shape: TemplateShape): PptxPlaceholder | undefined {
  if (!shape.placeholder) return;
  const { type, index } = shape.placeholder;
  return { type: strings(type) ?? 'obj', ...optionalField('index', Number.isSafeInteger(index) ? Number(index) : undefined) };
}

export function slideTemplate(presentation: TemplatePresentation, slide: TemplateSlide, layoutPath: string | undefined, masterPath: string | undefined) {
  const path = layoutPath ?? slide.layout?.partPath;
  const layouts = presentation.layouts.filter(item => item.partPath === path);
  const layout = layouts[0];
  if (layouts.length > 1 || layoutPath && !layout || masterPath && layout?.master?.partPath !== masterPath) {
    throw new Error('无法唯一匹配所选母版和版式。');
  }
  const current = layout !== undefined && slide.layout?.partPath === path;
  const bindings = pptxLayoutBindings(current ? slide.elements : [], layout?.effectiveElements ?? layout?.elements ?? [], slot);
  const slots = bindings.map(({ shape, info, bound, ambiguous, compatible }) => {
    const status = ambiguous ? 'ambiguous' : !current ? 'template' : !compatible ? 'type-mismatch' : !bound ? 'empty' : 'bound';
    const locks = bound?.locks ?? {};
    const restrictions = [
      ...(!['bound','template'].includes(status) ? [status] : []),
      ...(['noSelect', 'noTextEdit', 'noChangeAspect', 'noResize'].filter(key => locks[key] === true)),
      ...(info.index === undefined ? ['implicit-index'] : []),
    ];
    const accepts = info.type === 'obj' ? ['text','image','table','chart','diagram','media']
      : ['title','ctrTitle','subTitle','body'].includes(info.type) ? ['text']
      : ({ pic:['image'], tbl:['table'], chart:['chart'], media:['media'], dgm:['diagram'] })[info.type] ?? [];
    return { ...info, status, layoutShapeId: shape.id, source: bound?.placeholderSources ?? shape.placeholderSources,
      bounds: bound?.bounds ?? shape.bounds, accepts, restrictions,
      binding: { masterPartPath: layout?.master?.partPath, layoutPartPath: path, layoutShapeId: shape.id,
        type: info.type, index: info.index ?? 0, explicitIndex: info.index !== undefined },
      shapeId: compatible ? bound?.id : undefined, contentType: compatible ? bound?.type : undefined,
      text: compatible ? bound?.text?.slice(0, 200) : undefined };
  });
  const type = layout?.type;
  const nativeTitle = slots.some(item => ['title', 'ctrTitle'].includes(item.type));
  const contentSlots = slots.filter(item => !['title', 'ctrTitle', 'subTitle', 'dt', 'ftr', 'sldNum', 'hdr'].includes(item.type));
  const roles: string[] = [];
  const reasons: string[] = [];
  const evidence: string[] = [];
  const section = presentation.sections?.find(item => item.slideIds.includes(slide.id));
  const sectionStart = section?.slideIds[0] === slide.id;
  const title = slots.find(item => ['title','ctrTitle'].includes(item.type) && item.status === 'bound');
  const nativeText = title?.text?.trim();
  const first = presentation.slides[0]?.id === slide.id;
  if (current && first) evidence.push('first-slide');
  if (current && sectionStart) evidence.push('section-start');
  if (title) evidence.push('title-placeholder');
  if (!layout) reasons.push('missing-layout');
  else {
    if (type === 'title' || nativeTitle && slots.some(item => item.type === 'subTitle')
      || current && first && title && !contentSlots.length && !sectionStart) roles.push('cover');
    if (type === 'secHead' || current && sectionStart && title && !contentSlots.length) roles.push('section');
    if (nativeText && /^(?:目录|议程|目次|agenda|(?:table of )?contents|outline)$/iu.test(nativeText)) {
      roles.push('agenda');
      evidence.push('agenda-title');
    }
    if (current && !title && slide.elements.some(shape => !shape.placeholder && shape.text?.trim())) {
      reasons.push('unclassified-freeform-text');
    }
    if (contentSlots.length) roles.push('content');
    if (type === 'blank' && !slots.length && (!current || !slide.elements.length)) roles.push('blank');
    if (type === 'blank' && current && slide.elements.length) reasons.push('freeform-content');
    if (slots.some(item => item.status === 'ambiguous')) reasons.push('ambiguous-placeholders');
    if (!roles.length) reasons.push('insufficient-evidence');
  }
  return { masterPartPath: layout?.master?.partPath, layoutPartPath: path, nativeType: type,
    name: layout?.name, current, roles, reasons, slots, evidence,
    ...(current && section ? { section: { id:section.id, start:sectionStart } } : {}) };
}

type UsedStyle = Pick<import('../presentationTypes.js').PresentationCharacterStyle, 'fontFamily' | 'fontSize' | 'color' | 'textPaint' | 'bold' | 'italic'>;
function runStyle(run: UsedStyle, fonts: Fonts) {
  const family = strings(run.fontFamily);
  const token = family?.match(/^\+(mj|mn)-(lt|ea|cs)$/u);
  const key = token ? (token[1] === 'mj' ? 'major' : 'minor')
    + (token[2] === 'lt' ? 'Latin' : token[2] === 'ea' ? 'EastAsian' : 'ComplexScript') : undefined;
  return { fontFamily: key ? strings(fonts[key]) : family,
    ...(key ? { themeFont: family, themeKey: key } : {}),
    fontSize: typeof run.fontSize === 'number' ? run.fontSize : undefined,
    color: strings(run.color) ?? strings(run.textPaint && 'color' in run.textPaint ? run.textPaint.color : undefined),
    bold: run.bold === true, italic: run.italic === true };
}

// Count each text run once. A run without explicit font data is unresolved,
// not evidence that a typeface is missing from the user's computer.
export function inspectTextStyles(presentation: Presentation, selected: number | undefined, offset: number, limit: number) {
  const counts = { slide: 0, table: 0, layout: 0, master: 0 };
  const buckets = () => ({ fonts: new Map<string, number>(), sizes: new Map<string, number>(), colors: new Map<string, number>() });
  const frequencies = buckets();
  const breakdown = Object.fromEntries(Object.keys(counts).map(owner => [owner,
    { direct:buckets(), effective:buckets(), theme:new Map<string, number>() }]));
  const add = (bucket:ReturnType<typeof buckets>, style:ReturnType<typeof runStyle>, direct = false) => {
    count(bucket.fonts, direct ? style.themeFont ?? style.fontFamily : style.fontFamily);
    count(bucket.sizes, style.fontSize === undefined ? undefined : String(style.fontSize));
    count(bucket.colors, style.color);
  };
  const count = (map: Map<string, number>, value: string | undefined) => { if (value) map.set(value, (map.get(value) ?? 0) + 1) };
  const top = (map: Map<string, number>) => ({ distinct: map.size, mostUsed: [...map.entries()]
    .sort(([a, x], [b, y]) => y - x || (a < b ? -1 : a > b ? 1 : 0)).slice(0, 20)
    .map(([value, runs]) => ({ value, runs })) });
  type Location = { page: number; slideId: string } | { masterPartPath: string | undefined; layoutPartPath?: string };
  type Style = ReturnType<typeof runStyle>;
  const items: (Location & {
    shapeId: string; owner: keyof typeof counts; cellId: string | undefined;
    paragraph: number; run: number; text: string; effective: Style; direct?: Style;
    sources: ReturnType<typeof effectivePptxRun>['sources'];
  })[] = [];
  let total = 0, unresolvedFonts = 0, themeReferences = 0;
  const visit = (owner: 'slide' | 'layout' | 'master', location: Location, shapes: readonly Shape[], direct: readonly Shape[], fonts: Fonts) => {
    const byId = new Map(direct.map(shape => [shape.id, shape]));
    for (const shape of shapes) {
      const authored = byId.get(shape.id);
      const target = { ...location, shapeId: shape.id };
      function body(actual: Shape['textBody'], source: Shape['textBody'], cellId?: string) {
        if (!actual) return;
        for (const [paragraph, block] of actual.paragraphs.entries()) {
          const original = source?.paragraphs[paragraph];
          for (const [run, element] of (block.runs ?? []).entries()) {
            if (!element.text) continue;
            const kind = owner === 'slide' && cellId ? 'table' : owner;
            counts[kind]++;
            const cascade = effectivePptxRun(block, element, fonts);
            const style = runStyle(cascade.values, fonts);
            const direct = original?.runs?.[run];
            const bucket = breakdown[kind];
            if (!bucket) continue;
            add(frequencies, style);
            add(bucket.effective, style);
            if (direct?.text === element.text) add(bucket.direct, runStyle(direct,fonts), true);
            if (!style.fontFamily) unresolvedFonts++;
            if (style.themeFont) {
              themeReferences++;
              count(bucket.theme,style.themeFont);
            }
            if (total++ < offset || items.length >= limit) continue;
            items.push({ ...target, owner: kind, cellId, paragraph, run, text: element.text.slice(0, 96),
              effective: style, sources: cascade.sources, ...(direct?.text === element.text ? { direct: runStyle(direct, fonts) } : {}) });
          }
        }
      }
      body(shape.textBody, authored?.textBody);
      const cells = new Map(authored?.rows?.flatMap(row => row.cells.map(cell => [cell.id, cell] as const)));
      for (const row of shape.rows ?? []) for (const cell of row.cells) {
        if (!cell.horizontalMerge && !cell.verticalMerge) body(cell.textBody, cells.get(cell.id)?.textBody, cell.id);
      }
      if (shape.children) visit(owner, location, shape.children, authored?.children ?? [], fonts);
    }
  };
  for (const [index, slide] of presentation.slides.entries()) {
    if (selected !== undefined && index !== selected) continue;
    visit('slide', { page: index + 1, slideId: slide.id }, slide.elements, slide.directElements ?? [], slide.theme?.fonts ?? {});
  }
  if (selected === undefined) {
    for (const master of presentation.masters) visit('master', { masterPartPath: master.partPath }, master.elements, master.elements, master.theme?.fonts ?? {});
    for (const layout of presentation.layouts) visit('layout', { layoutPartPath: layout.partPath, masterPartPath: layout.master?.partPath },
      layout.effectiveElements ?? layout.elements, layout.elements, layout.theme?.fonts ?? {});
  }
  const report = (bucket:ReturnType<typeof buckets>) => ({
    fonts:top(bucket.fonts), sizes:top(bucket.sizes), colors:top(bucket.colors),
  });
  const byOwner = Object.fromEntries(Object.entries(breakdown).map(([owner,bucket])=>[owner,{
    direct:report(bucket.direct), effective:report(bucket.effective), themeFonts:top(bucket.theme),
  }]));
  return { counts, byOwner, themeReferences, unresolvedFonts, fontSizeUnit: 'pt', measure: 'nonempty-runs',
    fonts: top(frequencies.fonts), sizes: top(frequencies.sizes), colors: top(frequencies.colors),
    excludes: ['speaker-notes', 'chart-labels', 'rendered-glyph-fallback'],
    runs: { total, offset, items, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
