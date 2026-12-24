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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { finishSteps } from '../workSteps.js';
import { staticModelPreview } from '../ast/model3d.js';
import { effectLayer } from './effectLayer.js';
import { paintOfficeChart } from '@mokrew/document/drawing/office-chart';
import { chartSize } from '@mokrew/document/drawing/slide-chart-scene';
import type { ChartScene } from '@mokrew/document/drawing/slide-chart-scene';
import type { DrawingFrame } from '@mokrew/pptx-shared/drawing-frame';
import { resolvePptxTable, pptxLineDash, pptxBayer, pptxHatchPaths } from '@mokrew/pptx-shared/pptx-table-style';
import { childDrawingFrame, pageFrame, shapeDrawingFrame } from '@mokrew/pptx-shared/drawing-frame';
import { createHash } from 'node:crypto';
import { pictureDevice } from '../pictureDevice.js';
import type { SKRSContext2D } from '@napi-rs/canvas';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { pptxPreviewResource } from './presentationProjection.js';
import { pptxPictureMeasurements } from '../presentation/pictureResources.js';
import { PPTX_PICTURE_MAXIMUM_AXIS, PPTX_PICTURE_MAXIMUM_PIXELS } from '../ast/pictureBatch.js';
import { decodePptxStaticPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { pageFonts } from './pageFonts.js';
import { EMU, localToPage, paintText } from './textLayout.js';
import type { Frame, RenderCell, Point } from './textLayout.js';
import { isPresentationTable, type PresentationTable, type PresentationSnapshot, type PresentationSlide, type PresentationDrawing } from '../presentationTypes.js';
import type { FitProfile } from '../compatibility/profiles.js';
export type RenderOptions = {
  scope?:string; slideId?:string; shapeId?:string; cellId?:string; snapshot?:string; page?:number;
  offset?:number; limit?:number; characterOffset?:number; characterLimit?:number; width?:number; height?:number;
  tablePolicy?:string; fitProfile?:FitProfile; renderTarget?:string; omitMasterDecoration?:boolean;
  detail?:boolean; noCache?:boolean; compareSaved?:boolean; output?:string; region?:Frame; expectedRegion?:Frame;
  issueKind?:string; expectedChanges?:readonly {slideId:string;region:Frame}[];
};
type Color = { kind?:string; color?:string; transparency?:number };
type PictureFill = {resourceId?:string; crop?:Partial<NonNullable<PresentationDrawing['crop']>>; diagramTint?:string};
type VectorPath = {d?:string; fill?:string; stroke?:boolean};
type Insets = {l?:number; t?:number; r?:number; b?:number};
type Paint = Color & {
  kind?:string; angle?:number; stops?:readonly (Color & {position:number})[];
  resourceId?:string; mode?:string; sourceBounds?:Insets; stretchBounds?:Insets;
  preset?:string; foreground?:Color; background?:Color;
};
type TableLayout = {
  slideId:string; shapeId:string; strategy:string; requiresReview:boolean; heights:number[]; proposedHeights:number[];
  currentBounds:Frame; proposedBounds:Frame; outside:boolean;
  constraints:{row:number; span:number; minimum:number; cellId:string}[];
  command?:{kind:string; commands:{kind:string; slideId:string; shapeId:string; heights?:number[]; bounds?:Frame}[]};
};

export const hash = (data: string | Uint8Array) => createHash('sha256').update(data).digest('hex');
export type Source = { ast: PresentationSnapshot; entries: ReadonlyMap<string, Uint8Array>; snapshot: string };
type Target = { shapeId: string; groupPath: string[]; layer: number; inherited: boolean; cellId?: string };
export type TextBox = Target & ReturnType<typeof paintText>;
export type Surface = Target & { polygon: Point[]; kind: string; opacity: number; role: string };

// Count explicit path verbs without a regex search per segment. A large
// path can contain hundreds of thousands of commands. Keep the previous
// Unicode case-folding rule for non-ASCII input, including malformed data.
const pathVerb = /[MLHVCSQTAZ]/iu;
const pathVerbs = Uint8Array.from({ length: 128 }, (_, i) => Number(pathVerb.test(String.fromCharCode(i))));
function pathCommandCount(data: string, remaining: number, signal?: AbortSignal): number {
  let count = 0;
  for (let i = 0; i < data.length; ++i) {
    const code = data.charCodeAt(i);
    if (code < 128 ? pathVerbs[code] : pathVerb.test(data.charAt(i))) {
      if (++count > remaining) break;
      if ((count & 4095) === 0) signal?.throwIfAborted();
    }
  }
  return Math.max(1, count);
}

export function pptxPagePixels(size: Pick<Frame,'width'|'height'>, options: RenderOptions) {
  const ratio = size.width / size.height;
  const width = options.width ?? (options.height === undefined ? 1280 : Math.round(options.height * ratio));
  const height = options.height ?? Math.round(width / ratio);
  if (![width, height].every(v => Number.isSafeInteger(v) && v >= 1 && v <= 4096) || width * height > 8_388_608 ||
    !(ratio > 0 && Number.isFinite(ratio))) throw new RangeError('单页宽高应为 1–4096 像素，总计不超过 8388608 像素。');
  return { width, height };
}

function paintColor(fill: Color & {width?:number}) {
  const color = fill.color;
  if (!color || !fill.transparency || !/^#[0-9a-f]{6}([0-9a-f]{2})?$/iu.test(color)) return color;
  const alpha = color.length === 9 ? parseInt(color.slice(7),16) : 255;
  return color.slice(0,7) + Math.round(alpha * (1 - Math.max(0,Math.min(100,fill.transparency)) / 100)).toString(16).padStart(2,'0');
}

function paint(ctx: SKRSContext2D, fill: Paint | undefined, w: number, h: number) {
  if (fill?.kind === 'solid' && fill.color) return paintColor(fill);
  if (fill?.kind !== 'gradient' || !fill.stops?.length) return;
  const angle = (fill.angle ?? 0) * Math.PI / 180;
  const dx = Math.cos(angle) * w / 2, dy = Math.sin(angle) * h / 2;
  const gradient = ctx.createLinearGradient(w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy);
  for (const stop of fill.stops) if (stop.color) gradient.addColorStop(Math.max(0, Math.min(1, stop.position / 100)), paintColor(stop) ?? stop.color);
  return gradient;
}

type ChartFrame = Target & { frame: DrawingFrame; width: number; height: number; scene: ChartScene; shape: PresentationDrawing };

const tracks = (sizes: number[], span: number) => {
  const sum = sizes.reduce((a, b) => a + b, 0);
  if (!sum || sizes.some(v => !(v > 0 && Number.isFinite(v)))) throw new Error('表格轨道尺寸无效。');
  const offsets = [0];
  for (const value of sizes) offsets.push(itemAt(offsets, offsets.length - 1) + value * span / sum);
  return offsets;
};

function opacity(fill?: Paint) {
  if (!fill || fill.kind === 'none') return 0;
  const alpha = fill.color && /^#[0-9a-f]{8}$/iu.test(fill.color) ? parseInt(fill.color.slice(7), 16) / 255 : 1;
  return Math.max(0, Math.min(1, alpha * (1 - (fill.transparency ?? 0) / 100)));
}

export function renderPage(source: Source, slide: PresentationSlide, options: RenderOptions, signal?: AbortSignal) {
  return finishSteps(renderPageSteps(source, slide, options, signal));
}

export function* renderPageSteps(source: Source, slide: PresentationSlide, options: RenderOptions, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const { Path2D } = pictureDevice();
  const { ast, entries } = source;
  const size = ast.presentation.slideSize;
  const { width, height } = pptxPagePixels(size, options);
  let ctx = pptxPictureCanvas(width, height);
  const effectBudget={pixels:16_777_216};
  const visualExtents:(Target & {polygon:Point[]})[]=[];
  const models = new Map(slide.models3d?.map(model=>[model.drawingId, model]));
  const resources = new Map<string, string>();
  const page = { ...optionalField('fitProfile', options.fitProfile), frame:pageFrame, typefaces: pageFonts(source, resources), ...size, sx: width / size.width, sy: height / size.height, theme: slide.theme ?? {}, remaining: 100_000 };
  const charts: ChartFrame[] = [];
  const diagramFonts = new Set<string>();
  const boxes: TextBox[] = [], surfaces: Surface[] = [], tables: TableLayout[] = [];
  const limitations = new Set<string>();
  let layer = 0;
  const failures: (Partial<Target> & {slideId:string;reason:string;resourceId?:string;relationshipId?:string})[] = [];
  const images = new Map<string, ReturnType<typeof decodePptxStaticPicture>>();
  let pixelsRemaining = PPTX_PICTURE_MAXIMUM_PIXELS, commandsRemaining = 250_000;
  function problem(target: Target | undefined, reason: string, resourceId?: string, relationshipId?: string) {
    failures.push({ ...target, slideId: slide.id, reason, ...optionalField('resourceId', resourceId), ...optionalField('relationshipId', relationshipId) });
    limitations.add(reason + ':' + (resourceId ?? target?.shapeId ?? 'background'));
  }
  // A missing or undecodable visual is an explicit static placeholder.
  // Keep the failure in metadata so pixel checks cannot claim fidelity.
  function placeholder(w: number, h: number, video = false) {
    if (!(w > 0 && h > 0)) return;
    ctx.save();
    ctx.fillStyle = '#EFF2F6';
    ctx.fillRect(0,0,w,h);
    ctx.translate(w/2,h/2);
    const unit = Math.min(w,h)/10;
    ctx.scale(unit,unit);
    ctx.strokeStyle = '#586A80';
    ctx.lineWidth = .28;
    ctx.lineJoin = 'round';
    ctx.strokeRect(-2.55,-1.9,5.1,3.8);
    ctx.beginPath();
    if (video) {
      ctx.moveTo(-.75,-1.1); ctx.lineTo(1.2,0); ctx.lineTo(-.75,1.1); ctx.closePath();
    } else {
      ctx.moveTo(-2.55,1.4); ctx.lineTo(-1,-.35); ctx.lineTo(1.2,1.9);
      ctx.moveTo(-2.9,-2.45); ctx.lineTo(2.9,2.45);
    }
    ctx.stroke();
    ctx.restore();
  }
  const picture = (id: string, crop: Partial<NonNullable<PresentationDrawing['crop']>> | undefined, w: number, h: number, target?: Target, tint?: string) => {
    signal?.throwIfAborted();
    const handle = pptxPreviewResource(ast, id);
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
      if (tint && /^#[\da-f]{6}$/iu.test(tint)) {
        if (img.width*img.height>pixelsRemaining) return problem(target,'image-budget',id);
        pixelsRemaining-=img.width*img.height;
        const rgb=[1,3,5].map(index=>parseInt(tint.slice(index,index+2),16));
        const offscreen=pptxPictureCanvas(img.width,img.height);
        offscreen.drawImage(img,0,0);
        const pixels=offscreen.getImageData(0,0,img.width,img.height),data=pixels.data;
        for (let index=0;index<data.length;index+=4) {
          const gray=(itemAt(data, index)*.299+itemAt(data, index+1)*.587+itemAt(data, index+2)*.114)/255;
          for (let channel=0;channel<3;channel++) data[index+channel]=itemAt(rgb, channel)+(255-itemAt(rgb, channel))*gray;
        }
        offscreen.putImageData(pixels,0,0);
        ctx.drawImage(offscreen.canvas,x,y,sw,sh,0,0,w,h);
      } else ctx.drawImage(img, x, y, sw, sh, 0, 0, w, h);
    } catch { problem(target, 'decode-image', id); }
  };
  function text(target: Target, rect: Frame, body: NonNullable<PresentationDrawing['textBody']>, cell?: RenderCell) {
    const box = { ...target, ...paintText(ctx, page, rect, body, cell, (id,x,y,side)=>{
      ctx.save();
      ctx.translate(x,y);
      try { picture(id,undefined,side,side,target); } finally { ctx.restore(); }
    }) };
    for (const reason of box.limitations) limitations.add(reason + ':' + target.shapeId);
    boxes.push(box);
    return box;
  }
  // Density patterns use the same 4 x 4 Bayer threshold and six-point
  // repeat unit as the workbench SVG tiles. Apply the cell-local transform
  // through CanvasPattern rather than iterating over arbitrary EMU bounds.
  function cellPaint(fill:Paint,w:number,h:number,target:Target) {
    const color=paint(ctx,fill,w,h);
    if(color){ctx.fillStyle=color;ctx.fillRect(0,0,w,h);return true}
    if(!fill.kind || fill.kind==='none')return true;
    if(fill.kind==='image' && fill.resourceId && fill.mode!=='tile') {
      const crop=fill.sourceBounds??{},stretch=fill.stretchBounds??{};
      const x=w*(stretch.l??0)/100, y=h*(stretch.t??0)/100;
      const width=w-x-w*(stretch.r??0)/100, height=h-y-h*(stretch.b??0)/100;
      if(!(width>0&&height>0))return false;
      ctx.save();
      ctx.beginPath();ctx.rect(0,0,w,h);ctx.clip();
      ctx.translate(x,y);
      ctx.globalAlpha=opacity(fill);
      picture(fill.resourceId,omitUndefined({left: crop.l,top: crop.t,right: crop.r,bottom: crop.b}),width,height,target);
      ctx.restore();
      return true;
    }
    if(fill.kind!=='pattern')return false;
    const match=/^pct(\d{1,3})$/u.exec(String(fill.preset));
    const hatch=fill.preset && Object.hasOwn(pptxHatchPaths,fill.preset)?pptxHatchPaths[fill.preset]:undefined;
    if(!hatch && (!match || Number(match[1])>100))return false;
    const tile=pptxPictureCanvas(8,8);
    tile.fillStyle=paintColor(fill.background??{})??'#ffffff';
    tile.fillRect(0,0,8,8);
    tile.fillStyle=paintColor(fill.foreground??{})??'#000000';
    if(hatch) {
      tile.strokeStyle=tile.fillStyle;
      tile.lineWidth=hatch[1];
      tile.stroke(new Path2D(hatch[0]));
    } else if (match) {
      const threshold=16*Number(match[1])/100;
      for(const [index,rank] of pptxBayer.entries()){
        if(rank<threshold)tile.fillRect(2*(index%4),2*Math.floor(index/4),2,2);
      }
    }
    const pattern=ctx.createPattern(tile.canvas,'repeat');
    if(!pattern)return false;
    pattern.setTransform({a:6*EMU/8,d:6*EMU/8});
    ctx.fillStyle=pattern;
    ctx.fillRect(0,0,w,h);
    return true;
  }
  function table(shape: PresentationTable, target: Target, w: number, h: number) {
    const style = resolvePptxTable(ast.presentation, slide, shape);
    const frameFill = paint(ctx, style.tableFill, w, h);
    if (frameFill) { ctx.fillStyle = frameFill; ctx.fillRect(0, 0, w, h) }
    const heights: number[] = shape.rows.map(r => r.height), next = heights.slice();
    const xs = tracks(shape.columns.map(c => c.width), w), ys = tracks(heights, h);
    const rowScale = h / heights.reduce((a, b) => a + b, 0);
    const constraints: { row: number; span: number; minimum: number; cellId: string }[] = [];
    let manual = !!(shape.rotation || shape.locks?.noResize || target.groupPath.length || target.inherited);
    for (const row of shape.rows) for (const cell of row.cells) {
      if (cell.horizontalMerge || cell.verticalMerge) continue;
      const { column, row: index, rowSpan = 1, columnSpan = 1 } = cell;
      const left = xs[column], right = xs[column + columnSpan], y = ys[index], bottom = ys[index + rowSpan];
      if (left === undefined || right === undefined || y === undefined || bottom === undefined) {
        limitations.add('invalid-cell:' + cell.id); manual = true; continue;
      }
      const x = style.rtl ? w - right : left;
      const rect = { x, y, width: right - left, height: bottom - y };
      if (!(rect.width > 0 && rect.height > 0)) { limitations.add('invalid-cell:' + cell.id); manual = true; continue }
      const appearance = style.cellAppearance(index, column);
      ctx.save();
      ctx.translate(x, y);
      if(!cellPaint(appearance.fill,rect.width,rect.height,{...target,cellId:cell.id})) limitations.add('cell-fill:' + cell.id);
      ctx.restore();
      if (!cell.textBody) continue;
      const box = text({ ...target, cellId: cell.id }, rect, cell.textBody, { ...cell, styleText: appearance.text });
      if (box.rotated || !box.measured || box.overflow.x || box.limitations.length) manual = true;
      if (!cell.text) continue;
      constraints.push({ row: index, span: rowSpan, minimum: Math.ceil(box.requiredHeight / rowScale), cellId: cell.id });
    }
    for (const c of constraints.sort((a, b) => a.span - b.span)) {
      const sum = next.slice(c.row, c.row + c.span).reduce((a, b) => a + b, 0);
      if (c.minimum > sum) {
        const row = c.row + c.span - 1;
        next[row] = itemAt(next, row) + (c.minimum - sum);
      }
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
      currentBounds: { ...shape.bounds }, proposedBounds: bounds, outside, constraints, ...optionalField('command', command) });
    style.visitEdges((position, line) => {
      if (!line || line.kind === 'none' || line.width === 0) return;
      const color = paint(ctx, line.fill ?? line, w, h);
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
  // A document font may be registered process-wide during painting. Keep
  // that pass synchronous until page.typefaces.close() removes its aliases.
  const canPause = !ast.presentation.embeddedFonts?.length;
  let visited = 0;
  function* visit(shapes: readonly PresentationDrawing[], groupPath: string[], inherited: boolean, parent = pageFrame, diagramOwner?: Target): Generator<void | 'dispatch', void, void> {
    for (const shape of shapes ?? []) {
      // Bound both elapsed paint time and objects processed between turns.
      if (canPause) yield ++visited % 8 === 0 ? 'dispatch' : undefined;
      signal?.throwIfAborted();
      if (shape.hidden || inherited && shape.placeholder) continue;
      if (++layer > 10000 || groupPath.length > 64) throw new RangeError('页面对象或组合层数超出预览上限。');
      if (!shape.bounds) { limitations.add('missing-frame:' + shape.id); continue }
      const { x, y, width: w, height: h } = shape.bounds;
      if (![x, y, w, h].every(Number.isFinite)) { limitations.add('invalid-frame:' + shape.id); continue }
      const target = diagramOwner ?? { shapeId: shape.id, groupPath, layer, inherited };
      const drawing = {bounds:shape.bounds,...optionalField('rotation', shape.rotation),...optionalField('flipHorizontal', shape.flipHorizontal),...optionalField('flipVertical', shape.flipVertical)};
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
        yield* visit(shape.children, [...groupPath, shape.id], inherited, nested.toPage ? nested : page.frame, diagramOwner);
        finish();
        continue;
      }
      const polygon = localToPage(page.frame)({ x: 0, y: 0, width: w, height: h });
      if (!diagramOwner) surfaces.push({ ...target, polygon, kind: shape.type, opacity: shape.type === 'image' ? Math.min(1,Math.max(0,1-(shape.transparency ?? 0)/100))
          : shape.posterResourceId ? 1 : opacity(shape.fill),
        role: shape.decorative ? 'decorative' : inherited || w * h >= size.width * size.height * 0.9
          ? 'background' : shape.text?.trim() ? 'text' : 'decoration' });
      if (shape.appearance3d) limitations.add('drawing-3d:' + shape.id);
      if (shape.type === 'diagram') {
        const model=shape.diagram,view=model?.viewport,children=model?.drawing;
        if (!model || !view || !children?.length || !(view.width>0 && view.height>0) || diagramOwner) {
          limitations.add('diagram:'+target.shapeId);
        } else {
          // A drawing cache is an internal visual representation of this
          // frame. Child ids are local to the diagram part, never slide ids.
          const nested=childDrawingFrame(parent,shape.id,drawing,view);
          const count=boxes.length;
          ctx.beginPath();ctx.rect(0,0,w,h);ctx.clip();
          ctx.scale(w/view.width,h/view.height);
          ctx.translate(-(view.x??0),-(view.y??0));
          yield* visit(children,[...groupPath,shape.id],inherited,nested.toPage?nested:page.frame,target);
          for (const box of boxes.splice(count)) for (const font of box.fonts) diagramFonts.add(JSON.stringify(font));
          if(model.readOnlyReason)limitations.add('diagram:'+target.shapeId);
        }
      }
      else if (shape.type === 'table') {
        if (!isPresentationTable(shape)) throw new Error('Invalid PPTX table grid');
        table(shape, target, w, h);
      }
      else if (shape.type === 'chart') {
        const sources = shape.plots?.length ? shape.plots.flatMap(p=>p.series ?? []) : shape.series ?? [];
        const count = sources.reduce((sum,s)=>sum + Math.max(s.values?.length ?? 0,'yValues' in s && isList(s.yValues) ? s.yValues.length : 0,s.categories?.length ?? 0),0);
        if (count > 10000 || sources.length > 256) problem(target,'chart-budget');
        else if (!count || !(w>0 && h>0)) limitations.add('unsupported-chart:' + shape.id);
        else {
          const scene: ChartScene = [];
          ctx.save();
          ctx.beginPath(); ctx.rect(0,0,w,h); ctx.clip();
          ctx.scale(w/chartSize.width,h/chartSize.height);
          paintOfficeChart(ctx,shape,page.theme.colors ?? {},scene);
          ctx.restore();
          charts.push({ ...target, frame:page.frame, width:w, height:h, shape, scene });
          if ((shape.plots?.length ?? 0) > 1 || !shape.chartType || !['line','pie','bar','scatter','area'].includes(shape.chartType)) {
            limitations.add('chart-simplified:' + shape.id);
          }
        }
      }
      else {
        const geometry = shape.geometry;
        if (geometry && 'unavailable' in geometry && geometry.unavailable && typeof geometry.unavailable === 'object'
            && 'reason' in geometry.unavailable && typeof geometry.unavailable.reason === 'string')
          limitations.add(geometry.unavailable.reason + ':' + shape.id);
        const paths: readonly VectorPath[] = geometry && 'paths' in geometry ? geometry.paths ?? [] : [];
        const fill = paint(ctx, shape.fill, w, h);
        // A static frame uses the poster. Reading the stream here would
        // load the entire movie and misreport it as an unsupported image.
        const media = shape.type === 'video' || shape.type === 'audio';
        const model = !inherited && shape.type === 'image' && models.get(shape.id);
        const modelImage = model ? staticModelPreview(model, shape.resourceId) : undefined;
        for (const reason of modelImage?.issues ?? []) limitations.add(reason + ':' + shape.id);
        if (media && !shape.resourceId && !shape.externalSource) limitations.add('missing-media-source:' + shape.id);
        if (shape.type === 'video' && !shape.posterResourceId) {
          limitations.add((shape.posterExternalSource ? 'external-poster:' : 'missing-poster:') + shape.id);
        }
        const pictureFill:PictureFill | undefined = shape.fill && 'resourceId' in shape.fill ? shape.fill : undefined;
        const pictureId = media ? shape.posterResourceId : shape.type === 'image'
          ? modelImage?.previewResourceId ?? shape.resourceId ?? pictureFill?.resourceId : pictureFill?.resourceId ?? shape.previewResourceId ?? shape.embeddedObject?.fallback?.resourceId;
        const stroke = shape.line && (!('kind' in shape.line) || shape.line.kind !== 'none') && shape.line.width !== 0;
        if (shape.pictureEffects?.length) limitations.add('effects:' + shape.id);
        if (shape.fill && shape.fill.kind !== 'none' && !fill && !pictureId) limitations.add('fill:' + shape.id);
        if (!['shape', 'connector', 'image'].includes(shape.type)) limitations.add(shape.type + ':' + shape.id);
        let clipPath: InstanceType<typeof Path2D> | undefined;
        for (const path of paths.length ? paths : [{}]) {
          signal?.throwIfAborted();
          const data = path.d ?? '';
          const commands = data.length > 4_194_304 ? Infinity : pathCommandCount(data, commandsRemaining, signal);
          if (commands > commandsRemaining) {
            problem(target, 'geometry-budget');
            break;
          }
          commandsRemaining -= commands;
          let d: InstanceType<typeof Path2D>;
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
            const before = failures.length;
            picture(pictureId, shape.crop ?? pictureFill?.crop, w, h, target,
              pictureFill?.diagramTint);
            if (failures.length > before) placeholder(w, h);
          } finally { ctx.restore(); }
        } else if (shape.type === 'image') {
          placeholder(w, h);
          const sources = shape.pictureSources;
          const source = sources?.embedded ?? sources?.link ?? sources?.vector ?? sources?.vectorLink;
          problem(target, shape.externalSource || source?.targetMode === 'External' ? 'external-image' : 'missing-image',
            source?.missingPart, source?.relationshipId ?? shape.relationshipId);
        } else if (shape.type === 'embedded-object' || shape.type === 'video') {
          if (shape.type === 'embedded-object') limitations.add('missing-object-preview:' + shape.id);
          placeholder(w, h, shape.type === 'video');
        }
        if (shape.textBody && shape.text?.length) {
          const r = geometry && 'textBounds' in geometry ? geometry.textBounds : undefined;
          text(target, r ? { x: r.left, y: r.top, width: r.right - r.left, height: r.bottom - r.top } :
            { x: 0, y: 0, width: w, height: h }, shape.textBody);
        }
      }
      finish();
    }
  }
  const bg = slide.background?.fill;
  try {
    ctx.scale(page.sx, page.sy);
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, size.width, size.height);
    const color = paint(ctx, bg, size.width, size.height);
    if (color) { ctx.fillStyle = color; ctx.fillRect(0, 0, size.width, size.height) }
    const pictureFill:PictureFill | undefined = bg && 'resourceId' in bg ? bg : undefined;
    if (pictureFill?.resourceId) picture(pictureFill.resourceId, pictureFill.crop, size.width, size.height);
    const inherited = options.omitMasterDecoration
      ? slide.inheritedElements.filter(shape => shape.inheritedFrom !== 'master')
      : slide.inheritedElements;
    yield* visit(inherited, [], true);
    yield* visit(slide.elements, [], false);
  } finally { page.typefaces.close(); }
  yield;
  signal?.throwIfAborted();
  // Retain the original sort order without losing each face's type in a JSON round trip.
  const byFont = new Map(boxes.flatMap(box => box.fonts.map(font => [JSON.stringify(font),font] as const)));
  const fonts = [...byFont.keys()].sort().flatMap(key => byFont.get(key) ?? []);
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
  // A flattened preview may omit an authored effect. Bind each such note
  // to a clamped pixel rectangle, including the painted effect footprint.
  const appearanceCrops: { shapeId: string; inherited: boolean; groupPath: string[]; reason: string; coverage: string;
    pixels?: { x: number; y: number; width: number; height: number } }[] = [];
  const extents = new Map(visualExtents.map(item => [item.layer,item.polygon]));
  for (const drawing of surfaces) {
    for (const reason of ['effects','fill','text-warp','text-3d','drawing-3d','ink','reflection-transform']) {
      if (!limitations.has(reason + ':' + drawing.shapeId)) continue;
      const points: Point[] = extents.get(drawing.layer) ?? drawing.polygon;
      const left = Math.min(...points.map(point=>point.x)) * page.sx;
      const top = Math.min(...points.map(point=>point.y)) * page.sy;
      const right = Math.max(...points.map(point=>point.x)) * page.sx;
      const bottom = Math.max(...points.map(point=>point.y)) * page.sy;
      const x = Math.max(0,Math.min(width,Math.floor(left)));
      const y = Math.max(0,Math.min(height,Math.floor(top)));
      const crop = {
        x, y, width: Math.max(0, Math.min(width,Math.ceil(right)) - x),
        height: Math.max(0, Math.min(height,Math.ceil(bottom)) - y),
      };
      appearanceCrops.push({ shapeId:drawing.shapeId, inherited:drawing.inherited,
        groupPath:drawing.groupPath, reason, coverage:reason==='reflection-transform' ? 'approximate' : 'not-rendered',
        ...optionalField('pixels', right>left && bottom>top && crop.width && crop.height ? crop : undefined) });
    }
  }
  const metadata = { slideId: slide.id, layoutHash:hash(JSON.stringify(description)),
    drawingCount:surfaces.length, lineCount:boxes.reduce((sum,box)=>sum+box.lineCount,0), width, height, size: { ...size }, renderer: 'mokrew-canvas-v1', fonts,
    fontHash: hash(JSON.stringify(fonts)), themeHash: hash(JSON.stringify(page.theme)), resources: Object.fromEntries(resources),
    ...(visualExtents.length ? {visualExtents:visualExtents.slice(0,256),visualExtentsTruncated:visualExtents.length>256} : {}),
    ...(appearanceCrops.length ? { appearanceCrops:appearanceCrops.slice(0,256),appearanceCropsTruncated:appearanceCrops.length>256 } : {}),
    failures: failures.slice(0, 256), failureCount: failures.length, incomplete: !!failures.length,
    limitations: [...limitations], unchecked: ['glyph-coverage', 'office-fidelity'] };
  return { ctx, page, metadata, boxes, surfaces, tables, charts, description };
}
export type Raster = ReturnType<typeof renderPage>;
