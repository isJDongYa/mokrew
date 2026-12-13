import type { Shape, Slide, Presentation } from './agentView.js';

type Fields = Readonly<Record<string, unknown>>;
const fields = (value: unknown): Fields => value && typeof value === 'object' ? value as Fields : {};
const strings = (value: unknown) => typeof value === 'string' && value ? value : undefined;
const known = new Set(['shape', 'image', 'table', 'chart', 'group', 'connector', 'diagram', 'ink', 'video', 'audio']);

// Candidates describe the selected AST node, not permission to write. The
// service checks mode, revision and modification credentials on every preflight.
export function objectCapabilities(presentation: Presentation, shape: Shape, options: Fields, unsigned: boolean,
  cell?: Fields, ancestors: readonly Shape[] = []) {
  const properties = presentation.package?.properties?.custom;
  const final = properties?.some(p => p.name === '_MarkAsFinal' && p.value === true);
  const signed = !unsigned && !!presentation.package?.specialParts?.signatures?.length;
  const locks = new Set([shape, ...ancestors].flatMap(drawing =>
    Object.entries(fields(drawing.locks)).filter(([, enabled]) => enabled === true).map(([name]) => name)));
  const blocked = signed ? 'signed' : final ? 'marked-final' : locks.has('noSelect') ? 'noSelect' : undefined;
  const possible = known.has(shape.type);
  const operations: { command: string; status: string; reason?: string; target?: Fields }[] = [];
  function offer(name: string, reason?: string, target?: Fields) {
    const restriction = blocked || reason;
    operations.push({ command: 'presentation.' + name, status: restriction ? 'blocked' : 'candidate', reason: restriction, target });
  }
  const lock = (name: string) => locks.has(name) ? name : undefined;
  if (possible) {
    offer('setShapeTransform', !shape.bounds ? 'missing-bounds' : lock('noMove') && lock('noResize') && lock('noRot') ? 'transform-locked' : undefined);
    offer('setShapeName');
  }
  if (shape.type === 'shape' && shape.textBody) offer('setShapeText', lock('noTextEdit'));
  if (shape.type === 'table') {
    const reason = cell?.horizontalMerge || cell?.verticalMerge ? 'merged-cell-use-owner' : lock('noTextEdit');
    offer('setTableCellText', reason, cell ? { cellId: cell.id } : undefined);
    offer('setTableColumnWidth', lock('noResize'));
    offer('setTableRowHeight', lock('noResize'));
  }
  if (shape.type === 'image') {
    offer('replaceImage', lock('noChangePicture'));
    offer('setImageCrop', lock('noCrop'));
    offer('setPictureEffect', shape.canEditPictureEffects === false ? 'unsupported-effects' : undefined);
  }
  if (shape.type === 'audio' || shape.type === 'video') {
    offer('setMediaPlayback');
    offer('setMediaTrim', shape.externalSource ? 'external-media' : undefined);
    offer(shape.type === 'audio' ? 'replaceAudio' : 'replaceVideo');
  }
  if (shape.type === 'diagram') {
    offer('setDiagramNodeText', !shape.diagram ? 'missing-diagram' : undefined);
    offer('insertDiagramNode', shape.diagram?.canInsert ? undefined : 'unsupported-diagram-layout');
  }
  let chart;
  if (shape.type === 'chart') {
    const appearance = shape.chartAppearance;
    const multiple = Array.isArray(shape.plots) && shape.plots.length > 1;
    const reason = multiple ? 'multiple-plots' : !appearance ? 'unsupported-plot' : undefined;
    const series = shape.series?.[Number(options.seriesIndex ?? 0)];
    if (!series && (options.seriesIndex !== undefined || options.pointIndex !== undefined)) throw new Error('图表系列不存在。');
    const native = appearance?.series.find(s => s.index === series?.index);
    const target = { seriesIndex: series?.index, pointIndex: options.pointIndex };
    const workbook = shape.workbookAst;
    const dataReason = multiple ? 'multiple-plots' : !workbook ? 'no-local-workbook' : workbook.signed ? 'signed-workbook' : undefined;
    chart = { type: shape.chartType, plot: appearance?.plot, source: fields(shape.sourceWorkbook).kind,
      embeddedWorkbook: !!workbook, seriesIndex: series?.index, seriesPosition: options.seriesIndex ?? 0,
      pointIndex: options.pointIndex, canAddSeries: appearance?.canAddSeries === true };
    offer('setChartElementFill', reason ?? (appearance?.plot !== 'column' ? 'column-only' : !native ? 'missing-series'
      : options.pointIndex !== undefined && !native.indices.includes(Number(options.pointIndex)) ? 'missing-point' : undefined), target);
    offer('setChartType', reason ?? (!shape.canChangeChartType || appearance?.hiddenSeries?.length ? 'non-convertible' : undefined));
    offer('setChartTitle', reason ?? (appearance?.titleEditable === false ? 'linked-or-complex-title' : undefined));
    offer('addChartSeries', dataReason ?? (appearance?.canAddSeries ? undefined : 'unsupported-series-layout'));
  } else if (options.seriesIndex !== undefined || options.pointIndex !== undefined) {
    throw new Error('系列和数据点需要选择图表对象。');
  }
  const linked = !!shape.externalSource;
  return {
    readable: true, preview: !possible ? 'unverified' : linked ? 'external-dependency' : 'projection',
    editing: !possible ? 'preserve-only' : blocked ? 'blocked' : 'partial',
    reason: !possible ? 'unsupported-object' : blocked, restrictions: [...locks], operations, chart,
    next: signed ? 'remove-signatures-explicitly' : final ? 'resume-editing' : !possible ? 'preserve-original'
      : linked ? 'check-local-source' : 'preflight-command', requiresPreflight: true,
  };
}

type Slot = { type: string; index?: number };
function slot(shape: Shape): Slot | undefined {
  if (!shape.placeholder) return;
  const { type, index } = fields(shape.placeholder);
  return { type: strings(type) ?? 'obj', index: Number.isSafeInteger(index) ? Number(index) : undefined };
}

export function slideTemplate(presentation: Presentation, slide: Slide, layoutPath: string | undefined, masterPath: string | undefined) {
  const path = layoutPath ?? slide.layout?.partPath;
  const layouts = presentation.layouts.filter(item => item.partPath === path);
  const layout = layouts[0];
  if (layouts.length > 1 || layoutPath && !layout || masterPath && layout?.master?.partPath !== masterPath) {
    throw new Error('无法唯一匹配所选母版和版式。');
  }
  const current = layout !== undefined && slide.layout?.partPath === path;
  const live = current ? slide.elements.filter(s => slot(s)) : [];
  const definitions = (layout?.effectiveElements ?? layout?.elements ?? []).filter(s => slot(s));
  const slots = definitions.map(shape => {
    const info = slot(shape)!;
    const same = (s: Shape) => info.index !== undefined && slot(s)?.index === info.index;
    const matches = live.filter(same);
    const ambiguous = info.index === undefined || definitions.filter(same).length > 1 || matches.length > 1;
    const bound = ambiguous ? undefined : matches[0];
    const compatible = !bound || slot(bound)!.type === info.type || info.type === 'obj';
    const status = ambiguous ? 'ambiguous' : !current ? 'template' : !compatible ? 'type-mismatch' : !bound ? 'empty' : 'bound';
    return { ...info, status, layoutShapeId: shape.id, source: shape.placeholderSources, bounds: shape.bounds,
      shapeId: compatible ? bound?.id : undefined, contentType: compatible ? bound?.type : undefined,
      text: compatible ? bound?.text?.slice(0, 200) : undefined };
  });
  const type = layout?.type;
  const nativeTitle = slots.some(item => ['title', 'ctrTitle'].includes(item.type));
  const fields = slots.filter(item => !['title', 'ctrTitle', 'subTitle', 'dt', 'ftr', 'sldNum', 'hdr'].includes(item.type));
  const roles: string[] = [];
  const reasons: string[] = [];
  if (!layout) reasons.push('missing-layout');
  else {
    if (type === 'title' || nativeTitle && slots.some(item => item.type === 'subTitle')) roles.push('cover');
    if (type === 'secHead') roles.push('section');
    if (fields.length) roles.push('content');
    if (type === 'blank' && !slots.length && (!current || !slide.elements.length)) roles.push('blank');
    if (type === 'blank' && current && slide.elements.length) reasons.push('freeform-content');
    if (slots.some(item => item.status === 'ambiguous')) reasons.push('ambiguous-placeholders');
    if (!roles.length) reasons.push('insufficient-evidence');
  }
  return { masterPartPath: layout?.master?.partPath, layoutPartPath: path, nativeType: type,
    name: layout?.name, current, roles, reasons, slots };
}

function runStyle(value: unknown, fonts: Fields) {
  const run = fields(value);
  const family = strings(run.fontFamily);
  const token = family?.match(/^\+(mj|mn)-(lt|ea|cs)$/u);
  const key = token ? (token[1] === 'mj' ? 'major' : 'minor')
    + (token[2] === 'lt' ? 'Latin' : token[2] === 'ea' ? 'EastAsian' : 'ComplexScript') : undefined;
  return { fontFamily: key ? strings(fonts[key]) : family,
    ...(key ? { themeFont: family, themeKey: key } : {}),
    fontSize: typeof run.fontSize === 'number' ? run.fontSize : undefined,
    color: strings(run.color) ?? strings(fields(run.textPaint).color),
    bold: run.bold === true, italic: run.italic === true };
}

// Count each text run once. A run without explicit font data is unresolved,
// not evidence that a typeface is missing from the user's computer.
export function inspectTextStyles(presentation: Presentation, selected: number | undefined, offset: number, limit: number) {
  const counts = { slide: 0, table: 0, layout: 0, master: 0 };
  const frequencies = { fonts: new Map<string, number>(), sizes: new Map<string, number>(), colors: new Map<string, number>() };
  const count = (map: Map<string, number>, value: string | undefined) => { if (value) map.set(value, (map.get(value) ?? 0) + 1) };
  const top = (map: Map<string, number>) => ({ distinct: map.size, mostUsed: [...map.entries()]
    .sort(([a, x], [b, y]) => y - x || (a < b ? -1 : a > b ? 1 : 0)).slice(0, 20)
    .map(([value, runs]) => ({ value, runs })) });
  const items: Fields[] = [];
  let total = 0, unresolvedFonts = 0, themeReferences = 0;
  const visit = (owner: 'slide' | 'layout' | 'master', location: Fields, shapes: readonly Shape[], direct: readonly Shape[], fonts: Fields) => {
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
            const style = runStyle(element, fonts);
            count(frequencies.fonts, style.fontFamily);
            count(frequencies.sizes, style.fontSize === undefined ? undefined : String(style.fontSize));
            count(frequencies.colors, style.color);
            if (!style.fontFamily) unresolvedFonts++;
            if (style.themeFont) themeReferences++;
            if (total++ < offset || items.length >= limit) continue;
            const direct = original?.runs?.[run];
            items.push({ ...target, owner: kind, cellId, paragraph, run, text: element.text.slice(0, 96),
              effective: style, ...(direct?.text === element.text ? { direct: runStyle(direct, fonts) } : {}) });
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
    visit('slide', { page: index + 1, slideId: slide.id }, slide.elements, slide.directElements ?? [], fields(slide.theme?.fonts));
  }
  if (selected === undefined) {
    for (const master of presentation.masters) visit('master', { masterPartPath: master.partPath }, master.elements, master.elements, fields(master.theme?.fonts));
    for (const layout of presentation.layouts) visit('layout', { layoutPartPath: layout.partPath, masterPartPath: layout.master?.partPath },
      layout.effectiveElements ?? layout.elements, layout.elements, fields(layout.theme?.fonts));
  }
  return { counts, themeReferences, unresolvedFonts, fontSizeUnit: 'pt', measure: 'nonempty-runs',
    fonts: top(frequencies.fonts), sizes: top(frequencies.sizes), colors: top(frequencies.colors),
    excludes: ['speaker-notes', 'chart-labels', 'rendered-glyph-fallback'],
    runs: { total, offset, items, ...(offset + items.length < total ? { nextOffset: offset + items.length } : {}) } };
}
