import { effectLayer } from './effectLayer.js';
import { paintOfficeChart } from '@mokrew/document/drawing/office-chart';
import { chartSize } from '@mokrew/document/drawing/slide-chart-scene';
import type { ChartScene } from '@mokrew/document/drawing/slide-chart-scene';
import type { DrawingFrame } from '@mokrew/document/drawing/drawing-frame';
import { resolvePptxTable, pptxLineDash } from '@mokrew/document/drawing/pptx-table-style';
import { childDrawingFrame, pageFrame, shapeDrawingFrame } from '@mokrew/document/drawing/drawing-frame';
import { createHash } from 'node:crypto';
import { createRequire } from 'node:module';
import type { SKRSContext2D } from '@napi-rs/canvas';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { pptxPreviewResource } from './presentationProjection.js';
import { pptxPictureMeasurements } from '../presentation/pictureResources.js';
import { PPTX_PICTURE_MAXIMUM_AXIS, PPTX_PICTURE_MAXIMUM_PIXELS } from '../ast/pictureBatch.js';
import { decodePptxStaticPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { pageFonts } from './pageFonts.js';
import { EMU, localToPage, paintText } from './textLayout.js';
import type { Frame, Props, Point } from './textLayout.js';

const require = createRequire(import.meta.url);
export const hash = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex');
export type Source = { ast: Props; entries: ReadonlyMap<string, Uint8Array>; snapshot: string };
type Target = { shapeId: string; groupPath: string[]; layer: number; inherited: boolean; cellId?: string };
export type TextBox = Target & ReturnType<typeof paintText>;
export type Surface = Target & { polygon: Point[]; kind: string; opacity: number; role: string };

export function pptxPagePixels(size: Props, options: Props) {
  const ratio = size.width / size.height;
  const width = options.width ?? (options.height === undefined ? 1280 : Math.round(options.height * ratio));
  const height = options.height ?? Math.round(width / ratio);
  if (![width, height].every(v => Number.isSafeInteger(v) && v >= 1 && v <= 4096) || width * height > 8_388_608 ||
    !(ratio > 0 && Number.isFinite(ratio))) throw new RangeError('单页宽高应为 1–4096 像素，总计不超过 8388608 像素。');
  return { width, height };
}

function paintColor(fill: Props) {
  const color = fill.color;
  if (!fill.transparency || !/^#[0-9a-f]{6}([0-9a-f]{2})?$/iu.test(color)) return color;
  const alpha = color.length === 9 ? parseInt(color.slice(7),16) : 255;
  return color.slice(0,7) + Math.round(alpha * (1 - Math.max(0,Math.min(100,fill.transparency)) / 100)).toString(16).padStart(2,'0');
}

function paint(ctx: SKRSContext2D, fill: Props | undefined, w: number, h: number) {
  if (fill?.kind === 'solid' && fill.color) return paintColor(fill);
  if (fill?.kind !== 'gradient' || !fill.stops?.length) return;
  const angle = (fill.angle ?? 0) * Math.PI / 180;
  const dx = Math.cos(angle) * w / 2, dy = Math.sin(angle) * h / 2;
  const gradient = ctx.createLinearGradient(w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy);
  for (const stop of fill.stops) if (stop.color) gradient.addColorStop(Math.max(0, Math.min(1, stop.position / 100)), paintColor(stop));
  return gradient;
}

type ChartFrame = Target & { frame: DrawingFrame; width: number; height: number; scene: ChartScene; shape: Props };

const tracks = (sizes: number[], span: number) => {
  const sum = sizes.reduce((a, b) => a + b, 0);
  if (!sum || sizes.some(v => !(v > 0 && Number.isFinite(v)))) throw new Error('表格轨道尺寸无效。');
  const offsets = [0];
  for (const value of sizes) offsets.push(offsets.at(-1)! + value * span / sum);
  return offsets;
};

function opacity(fill?: Props) {
  if (!fill || fill.kind === 'none') return 0;
  const alpha = /^#[0-9a-f]{8}$/iu.test(fill.color) ? parseInt(fill.color.slice(7), 16) / 255 : 1;
  return Math.max(0, Math.min(1, alpha * (1 - (fill.transparency ?? 0) / 100)));
}

export function renderPage(source: Source, slide: Props, options: Props, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const { Path2D } = require('@napi-rs/canvas') as typeof import('@napi-rs/canvas');
  const { ast, entries } = source;
  const size = ast.presentation.slideSize;
  const { width, height } = pptxPagePixels(size, options);
  let ctx = pptxPictureCanvas(width, height);
  const effectBudget={pixels:16_777_216};
  const visualExtents:Props[]=[];
  const resources = new Map<string, string>();
  const page = { frame:pageFrame, typefaces: pageFonts(source, resources), ...size, sx: width / size.width, sy: height / size.height, theme: slide.theme ?? {}, remaining: 100_000 };
  const charts: ChartFrame[] = [];
  const boxes: TextBox[] = [], surfaces: Surface[] = [], tables: Props[] = [];
  const limitations = new Set<string>();
  let layer = 0;
  const failures: Props[] = [];
  const images = new Map<string, ReturnType<typeof decodePptxStaticPicture>>();
  let pixelsRemaining = PPTX_PICTURE_MAXIMUM_PIXELS, commandsRemaining = 250_000;
  function problem(target: Target | undefined, reason: string, resourceId?: string, relationshipId?: string) {
    failures.push({ ...target, slideId: slide.id, reason, resourceId, relationshipId });
    limitations.add(reason + ':' + (resourceId ?? target?.shapeId ?? 'background'));
  }
  const picture = (id: string, crop: Props | undefined, w: number, h: number, target?: Target) => {
    signal?.throwIfAborted();
    const handle = pptxPreviewResource(ast as Parameters<typeof pptxPreviewResource>[0], id);
    const bytes = handle && readPptxResourceBytes(ast, entries, id);
    if (!bytes || !handle) return problem(target, 'missing-image', id);
    if (!resources.has(id)) resources.set(id, hash(bytes));
    if (!['image/jpeg', 'image/png'].includes(handle.mimeType)) return problem(target, 'unsupported-image', id);
    let img = images.get(id);
    try {
      if (!img) {
        const size = pptxPictureMeasurements(bytes, handle.mimeType);
        if (!size) return problem(target, 'decode-image', id);
        if (size.width > PPTX_PICTURE_MAXIMUM_AXIS || size.height > PPTX_PICTURE_MAXIMUM_AXIS
          || size.width * size.height > pixelsRemaining) return problem(target, 'image-budget', id);
        pixelsRemaining -= size.width * size.height;
        img = decodePptxStaticPicture(bytes, handle.mimeType);
        images.set(id, img);
      }
    } catch { return problem(target, 'decode-image', id); }
    signal?.throwIfAborted();
    try {
      const x = img.width * (crop?.left ?? 0) / 100, y = img.height * (crop?.top ?? 0) / 100;
      const sw = img.width - x - img.width * (crop?.right ?? 0) / 100;
      const sh = img.height - y - img.height * (crop?.bottom ?? 0) / 100;
      if (sw <= 0 || sh <= 0) throw new Error('invalid crop');
      ctx.drawImage(img, x, y, sw, sh, 0, 0, w, h);
    } catch { problem(target, 'decode-image', id); }
  };
  function text(target: Target, rect: Frame, body: Props, cell?: Props) {
    const box = { ...target, ...paintText(ctx, page, rect, body, cell) };
    for (const reason of box.limitations) limitations.add(reason + ':' + target.shapeId);
    boxes.push(box);
    return box;
  }
  function table(shape: Props, target: Target, w: number, h: number) {
    const style = resolvePptxTable(ast.presentation, slide, shape);
    const frameFill = paint(ctx, style.tableFill, w, h);
    if (frameFill) { ctx.fillStyle = frameFill; ctx.fillRect(0, 0, w, h) }
    const heights: number[] = shape.rows.map((r: Props) => r.height), next = heights.slice();
    const xs = tracks(shape.columns.map((c: Props) => c.width), w), ys = tracks(heights, h);
    const rowScale = h / heights.reduce((a, b) => a + b, 0);
    const constraints: { row: number; span: number; minimum: number; cellId: string }[] = [];
    let manual = !!(shape.rotation || shape.locks?.noResize || target.groupPath.length || target.inherited);
    for (const row of shape.rows) for (const cell of row.cells) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const { column, row: index, rowSpan = 1, columnSpan = 1 } = cell;
      const x = style.rtl ? w - xs[column + columnSpan]! : xs[column]!, y = ys[index]!;
      const rect = { x, y, width: xs[column + columnSpan]! - xs[column]!, height: ys[index + rowSpan]! - y };
      if (!(rect.width > 0 && rect.height > 0)) { limitations.add('invalid-cell:' + cell.id); manual = true; continue }
      const appearance = style.cellAppearance(index, column);
      ctx.save();
      ctx.translate(x, y);
      const fill = paint(ctx, appearance.fill, rect.width, rect.height);
      if (fill) {
        ctx.fillStyle = fill; ctx.fillRect(0, 0, rect.width, rect.height);
      } else if (appearance.fill.kind && appearance.fill.kind !== 'none') limitations.add('cell-fill:' + cell.id);
      ctx.restore();
      if (!cell.textBody) continue;
      const box = text({ ...target, cellId: cell.id }, rect, cell.textBody, { ...cell, styleText: appearance.text });
      if (box.rotated || !box.measured || box.overflow.x || box.limitations.length) manual = true;
      if (!cell.text) continue;
      constraints.push({ row: index, span: rowSpan, minimum: Math.ceil(box.requiredHeight / rowScale), cellId: cell.id });
    }
    for (const c of constraints.sort((a, b) => a.span - b.span)) {
      const sum = next.slice(c.row, c.row + c.span).reduce((a, b) => a + b, 0);
      if (c.minimum > sum) next[c.row + c.span - 1]! += c.minimum - sum;
    }
    const bounds = { ...shape.bounds, height: Math.round(next.reduce((a, b) => a + b, 0) * rowScale) };
    const outside = bounds.y + bounds.height > size.height || bounds.y < 0 || bounds.x < 0 || bounds.x + bounds.width > size.width;
    const strategy = options.tablePolicy ?? 'fixed';
    const address = { slideId: slide.id, shapeId: target.shapeId };
    const command = strategy === 'grow' && !manual && !outside && bounds.height > h ? {
      kind: 'document.batch', commands: [
        { kind: 'presentation.setTableTrackSizes', ...address, heights: next },
        { kind: 'presentation.setShapeTransform', ...address, bounds },
      ],
    } : undefined;
    tables.push({ ...address, strategy, requiresReview: manual || outside || strategy === 'manual', heights, proposedHeights: next,
      currentBounds: { ...shape.bounds }, proposedBounds: bounds, outside, constraints, command });
    style.visitEdges((position, line) => {
      if (!line || line.kind === 'none' || line.width === 0) return;
      const color = paint(ctx, line.fill as Props | undefined ?? line, w, h);
      if (!color || line.compound && line.compound !== 'sng') limitations.add('table-borders:' + target.shapeId);
      if (!color) return;
      const [x1,y1,x2,y2] = position();
      ctx.save();
      ctx.strokeStyle = color;
      ctx.lineWidth = Number(line.width ?? .75) * EMU;
      ctx.lineCap = line.cap === 'rnd' ? 'round' : line.cap === 'sq' ? 'square' : 'butt';
      ctx.setLineDash((pptxLineDash(line) ?? []).map(length => length * ctx.lineWidth));
      ctx.beginPath(); ctx.moveTo(x1,y1); ctx.lineTo(x2,y2); ctx.stroke();
      ctx.restore();
    });
  }
  function visit(shapes: Props[], groupPath: string[], inherited: boolean, parent = pageFrame) {
    for (const shape of shapes ?? []) {
      signal?.throwIfAborted();
      if (shape.hidden || inherited && shape.placeholder) continue;
      if (++layer > 10000 || groupPath.length > 64) throw new RangeError('页面对象或组合层数超出预览上限。');
      if (!shape.bounds) { limitations.add('missing-frame:' + shape.id); continue }
      const { x, y, width: w, height: h } = shape.bounds;
      if (![x, y, w, h].every(Number.isFinite)) { limitations.add('invalid-frame:' + shape.id); continue }
      const target = { shapeId: shape.id, groupPath, layer, inherited };
      const drawing = {bounds:shape.bounds,rotation:shape.rotation,flipHorizontal:shape.flipHorizontal,flipVertical:shape.flipVertical};
      page.frame = shapeDrawingFrame(parent,drawing);
      ctx.save();
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((shape.rotation ?? 0) * Math.PI / 180);
      ctx.scale(shape.flipHorizontal ? -1 : 1, shape.flipVertical ? -1 : 1);
      ctx.translate(-w / 2, -h / 2);
      const destination=ctx;
      const offscreen=effectLayer(destination,shape,effectBudget,limitations,signal);
      if (offscreen) {
        visualExtents.push({...target,polygon:localToPage(page.frame)(offscreen.extent)});
        ctx=offscreen.content;
      }
      const finish = () => {
        ctx=destination;
        offscreen?.compose();
        ctx.restore();
      };
      if (shape.children?.length) {
        const child = shape.childBounds;
        if (child?.width && child.height) { ctx.scale(w / child.width, h / child.height); ctx.translate(-child.x, -child.y) }
        else limitations.add('group-transform:' + shape.id);
        const nested = child?.width && child.height ? childDrawingFrame(parent,shape.id,drawing,child) : page.frame;
        visit(shape.children, [...groupPath, shape.id], inherited, nested.toPage ? nested : page.frame);
        finish();
        continue;
      }
      const polygon = localToPage(page.frame)({ x: 0, y: 0, width: w, height: h });
      surfaces.push({ ...target, polygon, kind: shape.type, opacity: shape.type === 'image' ? Math.min(1,Math.max(0,1-(shape.transparency ?? 0)/100))
          : shape.posterResourceId ? 1 : opacity(shape.fill),
        role: shape.decorative ? 'decorative' : inherited || w * h >= size.width * size.height * 0.9
          ? 'background' : shape.text?.trim() ? 'text' : 'decoration' });
      if (shape.appearance3d) limitations.add('drawing-3d:' + shape.id);
      if (shape.type === 'table') table(shape, target, w, h);
      else if (shape.type === 'chart') {
        const sources: Props[] = shape.plots?.length ? shape.plots.flatMap((p: Props)=>p.series ?? []) : shape.series ?? [];
        const count = sources.reduce((sum,s)=>sum + Math.max(s.values?.length ?? 0,s.yValues?.length ?? 0,s.categories?.length ?? 0),0);
        if (count > 10000 || sources.length > 256) problem(target,'chart-budget');
        else if (!count || !(w>0 && h>0)) limitations.add('unsupported-chart:' + shape.id);
        else {
          const scene: ChartScene = [];
          ctx.save();
          ctx.beginPath(); ctx.rect(0,0,w,h); ctx.clip();
          ctx.scale(w/chartSize.width,h/chartSize.height);
          paintOfficeChart(ctx as unknown as CanvasRenderingContext2D,shape,page.theme.colors ?? {},scene);
          ctx.restore();
          charts.push({ ...target, frame:page.frame, width:w, height:h, shape, scene });
          if (shape.plots?.length > 1 || !['line','pie','bar','scatter','area'].includes(shape.chartType)) {
            limitations.add('chart-simplified:' + shape.id);
          }
        }
      }
      else {
        const paths: Props[] = shape.geometry?.paths ?? [];
        const fill = paint(ctx, shape.fill, w, h);
        // A static frame uses the poster. Reading the stream here would
        // load the entire movie and misreport it as an unsupported image.
        const media = shape.type === 'video' || shape.type === 'audio';
        const pictureId = media ? shape.posterResourceId : shape.type === 'image'
          ? shape.resourceId ?? shape.fill?.resourceId : shape.fill?.resourceId ?? shape.previewResourceId ?? shape.embeddedObject?.fallback?.resourceId;
        const stroke = shape.line && shape.line.kind !== 'none' && shape.line.width !== 0;
        if (shape.pictureEffects?.length) limitations.add('effects:' + shape.id);
        if (shape.fill && shape.fill.kind !== 'none' && !fill && !pictureId) limitations.add('fill:' + shape.id);
        if (!['shape', 'connector', 'image'].includes(shape.type)) limitations.add(shape.type + ':' + shape.id);
        let clipPath: InstanceType<typeof Path2D> | undefined;
        for (const path of paths.length ? paths : [{}]) {
          signal?.throwIfAborted();
          const data = path.d ?? '';
          let commands = 0;
          if (data.length <= 4_194_304) {
            const tokens = /[MLHVCSQTAZ]/giu;
            while (tokens.test(data)) {
              if (++commands > commandsRemaining) break;
              if (commands % 4096 === 0) signal?.throwIfAborted();
            }
          }
          if (data.length > 4_194_304 || Math.max(1,commands) > commandsRemaining) {
            problem(target, 'geometry-budget');
            break;
          }
          commandsRemaining -= Math.max(1,commands);
          let d;
          try { d = new Path2D(data || undefined); }
          catch { problem(target, 'invalid-geometry'); continue }
          if (path === paths[0] && data) clipPath = d;
          if (!path.d) d.rect(0, 0, w, h);
          if (path.fill !== 'none' && fill) { ctx.fillStyle = fill; ctx.fill(d) }
          if (path.stroke !== false && stroke) {
            ctx.lineWidth = (shape.line.width ?? 1) * EMU;
            ctx.strokeStyle = paintColor(shape.line) || '#333333';
            ctx.lineCap = shape.line.cap === 'rnd' ? 'round' : shape.line.cap === 'sq' ? 'square' : 'butt';
            ctx.lineJoin = shape.line.join === 'round' || shape.line.join === 'bevel' ? shape.line.join : 'miter';
            ctx.setLineDash((pptxLineDash(shape.line) ?? []).map(length => length * ctx.lineWidth));
            ctx.stroke(d);
          }
        }
        if (pictureId) {
          if (shape.pictureSources?.vector || shape.pictureSources?.vectorLink) {
            limitations.add('vector-compatible-preview:' + shape.id);
          }
          ctx.save();
          try {
            if (clipPath) ctx.clip(clipPath);
            ctx.globalAlpha = Math.max(0, Math.min(1, 1 - (shape.transparency ?? 0) / 100));
            picture(pictureId, shape.crop ?? shape.fill?.crop, w, h, target);
          } finally { ctx.restore(); }
        } else if (shape.type === 'image') {
          const sources = shape.pictureSources;
          const source = sources?.embedded ?? sources?.link ?? sources?.vector ?? sources?.vectorLink;
          problem(target, shape.externalSource || source?.targetMode === 'External' ? 'external-image' : 'missing-image',
            source?.missingPart, source?.relationshipId ?? shape.relationshipId);
        }
        if (shape.textBody && shape.text?.length) {
          const r = shape.geometry?.textBounds;
          text(target, r ? { x: r.left, y: r.top, width: r.right - r.left, height: r.bottom - r.top } :
            { x: 0, y: 0, width: w, height: h }, shape.textBody);
        }
      }
      finish();
    }
  }
  ctx.scale(page.sx, page.sy);
  ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, size.width, size.height);
  const bg = slide.background?.fill, color = paint(ctx, bg, size.width, size.height);
  if (color) { ctx.fillStyle = color; ctx.fillRect(0, 0, size.width, size.height) }
  if (bg?.resourceId) picture(bg.resourceId, bg.crop, size.width, size.height);
  try {
    visit(slide.inheritedElements, [], true);
    visit(slide.elements, [], false);
  } finally { page.typefaces.close(); }
  signal?.throwIfAborted();
  const fonts = [...new Set(boxes.flatMap(box => box.fonts.map(f => JSON.stringify(f))))].sort().map(f => JSON.parse(f));
  // Geometry is in EMUs, independent of output dimensions. The transcript
  // contains no text, bytes, or machine-local font paths.
  const description = {
    units:'EMU', size, background:hash(JSON.stringify(bg ?? null)),
    drawings:surfaces.map(({layer,shapeId,groupPath,inherited,kind,role,polygon,opacity}) =>
      ({layer,shapeId,groupPath,inherited,kind,role,polygon,opacity})),
    text:boxes.map(({shapeId,cellId,layer,lines,clippedRanges,overflow})=>({
      shapeId,cellId,layer,clippedRanges,overflow,
      lines:lines.map(({start,end,paragraph,column,bounds,baseline})=>({start,end,paragraph,column,bounds,baseline})),
    })),
  };
  const metadata = { slideId: slide.id, layoutHash:hash(JSON.stringify(description)),
    drawingCount:surfaces.length, lineCount:boxes.reduce((sum,box)=>sum+box.lineCount,0), width, height, size: { ...size }, renderer: 'mokrew-canvas-v1', fonts,
    fontHash: hash(JSON.stringify(fonts)), themeHash: hash(JSON.stringify(page.theme)), resources: Object.fromEntries(resources),
    ...(visualExtents.length ? {visualExtents:visualExtents.slice(0,256),visualExtentsTruncated:visualExtents.length>256} : {}),
    failures: failures.slice(0, 256), failureCount: failures.length, incomplete: !!failures.length,
    limitations: [...limitations], unchecked: ['glyph-coverage', 'office-fidelity'] };
  return { ctx, page, metadata, boxes, surfaces, tables, charts, description };
}
export type Raster = ReturnType<typeof renderPage>;
