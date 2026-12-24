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
import { type PdfOperation, type PdfPlacement, type PdfImageCrop } from './pdf-edit.js';
import { shape, list as listOf } from '@mokrew/contracts/response-checks';
import { setOptionalField, omitUndefined, optionalField, object, itemAt, finite, isList, isObject, numbers } from '@mokrew/contracts/field-values';
import { isBox, isGlyphRun, isMatrix, isPair, isQuad } from '@mokrew/contracts/pdf-values';
import { samePdfEditorNode, type PdfSelectedWidget, type PdfSelection } from './pdf-selection.js';
import { preparePrintRegions } from './pdf-print-regions.js';
import { renderPdfPageToCanvas } from '@mokrew/document/canvas/pdfCanvasDevice';
import { pdfTextMarkupLine } from '@mokrew/document/canvas/pdfMarkupGeometry';
import { readPdfRenderResources, replacePdfImageUrls } from '@mokrew/document/canvas/images';
import { bindPageKeys, createPageControls } from '@mokrew/document/ui/document-pages';
import type { PageMode } from '@mokrew/document/ui/document-pages';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { navigationItem } from '@mokrew/document/ui/office-workbench';
import { mountPdfBookmarkPane, pdfBookmarks, pdfViewTarget, type BookmarkOperation, type PdfBookmark } from './pdf-bookmark-pane.js';
import { pdfCommentPopups } from './pdf-comment-popups.js';
import { pdfReviewStates } from './pdf-review-panel.js';
import { pdfAnnotationTransformHandle, pdfImageContains, pdfImagePlacementMatrix, pdfImageTransformHandle, pdfWidgetBox } from './pdf-selection-transform.js';
import { mountPdfImageTools, pdfImageDimensions } from './pdf-image-tools.js';
import { mountPdfImageCrop } from './pdf-image-crop.js';
import { hitPdfVertexPath, pdfAnnotationVertexHandles, pdfAnnotationVertices } from './pdf-polygon-handles.js';
import { createPdfInlineTextEditor, editablePdfInlineRun, pdfNativeEditNotice,type PdfChooseReplacementFont, pdfInlinePage, isPdfInlineTarget, type PdfInlinePage } from './pdf-inline-text.js';
import { createPdfFreeTextEditor } from './pdf-free-text-editor.js';
import { placePdfTextTools,type PdfContext } from './pdf-context.js';
import type { PdfInlineTextChange } from './pdf-inline-text.js';
import { mountPdfGroupTools, pdfGroupBox } from './pdf-arrange-text.js';
import { createPdfTextBlockTransform } from './pdf-text-block-transform.js';
import { showPdfPageCrop } from './pdf-page-crop.js';
import type { PdfCropBox } from './pdf-page-crop.js';
import { pdfInsertionGap, pdfTextMarkupQuad, type PdfTextMarkup } from './pdf-text-markup.js';
import type { PdfPagePlacement, PdfPointPlacementPreview } from './pdf-page-placement.js';
import { pdfAlignmentGuides, pdfGeometryPreferences, type PdfGuidePositions } from './pdf-alignment-guides.js';
import type { PdfTextBlockTransformChange } from './pdf-text-block-transform.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { startPdfPresentation } from './pdf-presentation.js';
import { bindPdfTouch } from './pdf-touch.js';
import { bindPdfAnnotationDrawing, pdfMeasuredPath } from './pdf-annotation-drawing.js';
import { mountPdfInkEraser } from './pdf-ink-eraser.js';
import type { PdfDrawingCalibration, PdfShapePreview } from './pdf-annotation-drawing.js';
import { pdfGlyphAt, pdfGlyphHitGeometry, pdfInGlyphBounds } from './pdf-glyph-hit.js';
import type { PdfGlyphHit } from './pdf-glyph-hit.js';
import { pdfInferredReadingQuality, showPdfAccessibleReading } from './pdf-accessible-reading.js';
import type { PdfReadingQuality } from './pdf-accessible-reading.js';
import { mountPdfRasterTiles, pdfRasterPreviewScale } from './pdf-raster-tiles.js';
import { pdfPathAt, pdfPathShapes, pdfPointInClips } from './pdf-path-hit.js';
import { pdfObjectClipOverlay } from './pdf-object-panel.js';
import { editablePdfVector, mountPdfVectorEditor } from './pdf-vector-editor.js';
import type { PdfHitShape } from './pdf-path-hit.js';
import { containingPdfObjects, nextPdfObject, pdfObjectKey, pdfObjectPicks, updatePdfObjectSelection } from './pdf-object-picks.js';
import type { PdfObjectPick, PdfPickBox } from './pdf-object-picks.js';
import { pdfFieldTypeCaption, pdfPageFormWidget } from './pdf-form-controls.js';
import { editablePdfField } from './office-pdf.js';

type Fields = Record<string, unknown>;
type VerticalGlyph = { start: number; end: number; points: [number,number,number,number,number,number,number,number] };
const hasVerticalGlyphs = listOf(shape<VerticalGlyph>({start:finite,end:finite,points:isQuad}));
type Scale = 'width' | 'page' | number;
type PdfMode = PageMode | 'spread' | 'spreadContinuous';
export type PdfCanvasTool = 'general' | 'content' | 'annotation' | 'form' | 'fill' | 'redaction' | 'link';
type Anchor = { page: number; offset: number; inline: number };
export type PdfReadTarget={page:number;index:number;start:number;end:number;text:string};
export type PdfViewLocation = Anchor & { scale: Scale; rotation: number; mode: PdfMode; cover: boolean };
type Page = {
  number: number;
  width: number;
  height: number;
  stage: HTMLDivElement;
  surface: HTMLDivElement;
  scale: number;
  top: number;
  info: Fields;
  render?: AbortController;
  snapshot?: Fields;
  drawn?: number;
  drawnRatio?: number;
  tiles?: ReturnType<typeof mountPdfRasterTiles>;
  imagePreviews?: Map<string,string>;
};
type PageRow = { node: HTMLElement; members: Page[]; top: number; spacer?: HTMLElement };
type NavigationEdit = BookmarkOperation | Extract<PdfOperation, {operation:'addNamedDestination'|'updateNamedDestination'|'deleteNamedDestination'}>;
type Options = {
  snapshot: Fields;
  restore?: PdfViewLocation;
  page: number;
  storage: string;
  signal: AbortSignal;
  select: (page: number) => void;
  read: (page: number, signal: AbortSignal, print?: boolean, layers?: Record<string, boolean>, printComments?: boolean, printForms?:boolean, assistive?:boolean, printBox?:string, prefetch?:boolean) => Promise<Fields>;
  asset: (id: string, signal: AbortSignal) => Promise<string>;
  editing?: boolean;
  context?:PdfContext;
  exitTool?:()=>void;
  print?:()=>void;
  tool?: () => PdfCanvasTool;
  textOnly?: () => boolean;
  navigation?: HTMLElement;
  bookmarks?: { pane:HTMLElement; expanded:Map<string,boolean>; edit?:(edit:NavigationEdit)=>Promise<void> };
  commentPopups?: Map<string,boolean>;
  selectThumbnail?: (page: number, event: MouseEvent) => boolean;
  ready?: (page: number, projection: Fields) => void;
  status?: (page: number, count: number, label: string, zoom: number) => void;
  readingQuality?: (quality?: PdfReadingQuality) => void;
  picked?: (selection: PdfSelection) => void;
  draftChanged?: (dirty: boolean) => void;
  resetFieldAction?: (fieldName: string, widgetId: string) => void;
  offerOcr?:(region:boolean)=>void;
  capturePage?:()=>void;
  fillField?: (fieldName: string, value: string | string[] | null, selectedIndexes?: number[]) => Promise<void>;
  openSignatures?: () => void;
  annotateReading?: (edits:Fields[])=>void;
  formFocus?: { get: () => string | undefined; set: (id: string) => void };
  advanceFormFocus?: (from: string, to: string) => void;
  openEmbeddedLink?: (page:number,annotationId:string) => void;
  readClassicModel?: (annotationId:string, assetRef:string, signal:AbortSignal)=>Promise<Fields>;
  openClassicModelWindow?: (annotationId:string)=>void;
  annotationSelection?: () => Fields | undefined;
  annotationBatch?: () => Set<string> | undefined;
  drawingChanged?: (ended?:'escape'|'finish')=>void;
  continuousAnnotations?:()=>boolean;
  editAnnotationVertices?: (page:number,annotation:Fields,geometry:number[])=>void;
  objectSelection?: () => PdfSelection | undefined;
  takeHistoryCaret?: (page:number) => number | undefined;
  showObjectClips?: ()=>boolean;
  cropImage?: (page:number,image:Fields)=>void;
  replaceImage?: (anchor:HTMLElement,page:number,image:Fields)=>void;
  transformImage?: (page:number,image:Fields,placement:PdfPlacement)=>Promise<void>;
  transformWidget?: (field:Fields,widget:Fields,placement:PdfPlacement)=>Promise<void>;
  writeFreeText?: (edit:Fields)=>Promise<void>;
  moveAnnotation?: (page:number, annotation:Fields, placement:PdfPlacement)=>Promise<void>;
  exitLinkMode?: () => void;
  editText?: (change: PdfInlineTextChange,next?:PdfSelection) => Promise<void>;
  chooseReplacementFont?:PdfChooseReplacementFont;
  previewText?: (change: PdfInlineTextChange, signal: AbortSignal) => Promise<Fields>;
  transformTextBlock?: (page:number,blocks:readonly Fields[],change:PdfTextBlockTransformChange,offsets?:{dx:number;dy:number}[])=>Promise<void>;
};
const list = (value: unknown) => isList(value) ? value.map(object) : [];
const value = (input: unknown) => typeof input === 'number' && Number.isFinite(input) ? input : 0;
const percent = (input: number) => Math.min(400, Math.max(25, input));
const clampOffset = (input: number) => Math.min(1, Math.max(0, input));
const pixelsPerPoint = 96 / 72;
const spreadGap = 12;

function annotationForTool(tool:PdfCanvasTool, subtype:unknown): boolean {
  if (tool==='content' || tool==='fill') return false;
  if (tool==='form') return subtype==='Widget';
  if (tool==='redaction') return subtype==='Redact';
  if (tool==='link') return subtype==='Link';
  return tool!=='annotation' || subtype!=='Widget';
}

function safePdfLink(value: unknown, base?: unknown): URL | undefined {
  if (typeof value !== 'string' || !value.trim()) return;
  try {
    const link = new URL(value, typeof base === 'string' ? base : undefined);
    if (['https:', 'http:', 'mailto:'].includes(link.protocol)) return link;
  } catch { /* Leave malformed links unavailable. */ }
  return undefined;
}

async function paintPdfPageProjection(app: Workbench, data: Fields, scale: number, devicePixelRatio: number,
  asset: (name: string) => Promise<string>, signal: AbortSignal) {
  signal.throwIfAborted();
  const page = list(data.pages)[0];
  if (!page) throw new Error(app.tr('pdfPageUnavailable'));
  const canvas = element('canvas', 'pdf-page');
  const prepared = await replacePdfImageUrls(page, asset);
  signal.throwIfAborted();
  const renderResources = readPdfRenderResources(data.renderResources);
  await renderPdfPageToCanvas({
    canvas, page: prepared, renderResources, scale, devicePixelRatio,
    signal, browserRuntime: { window, document },
  });
  signal.throwIfAborted();
  return { page, canvas, prepared, renderResources };
}

function pdfImageScale(size: { width: number; height: number }, highQuality: boolean) {
  return Math.min(highQuality ? 300 / 72 : 2, (highQuality ? 4600 : 1800) / Math.max(size.width, size.height));
}

function pdfImageBlob(app: Workbench, canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error(app.tr('pdfPageUnavailable'))), 'image/png'));
}

export async function renderPdfPrintPage(app: Workbench, data: Fields, size: { width: number; height: number }, highQuality: boolean,
  asset: (name: string) => Promise<string>, signal: AbortSignal): Promise<Blob> {
  const scale=pdfImageScale(size,highQuality);
  const result=await paintPdfPageProjection(app, data, scale, 1, asset, signal);
  const blob=await pdfImageBlob(app, result.canvas);
  if(object(data.pdfAccess).printHigh!==false)await preparePrintRegions(blob,result.prepared,result.renderResources,result.canvas,scale,signal);
  return blob;
}

export function mountPdfReader(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement, options: Options) {
  const { signal, snapshot } = options;
  const local = (caption: Caption) => officeLabel(app, caption);
  const activeTool = () => options.tool?.() ?? 'general';
  const textOnly = () => activeTool()==='content' && options.textOnly?.()===true;
  let activateText:((span:HTMLElement,pointer?:MouseEvent)=>void)|undefined;
  let waitingForText:PdfReadTarget|undefined;
  const editingText = () => ['general', 'content'].includes(activeTool());
  function confirmExternalLink(anchor:HTMLElement,url:URL): void {
    anchor.focus({preventScroll:true});
    const panel=element('div','menu pdf-link-confirmation');
    panel.setAttribute('role','dialog');
    const title=local(['确认打开外部链接','Confirm external link']);
    panel.setAttribute('aria-label',title);
    const address=element('p','pdf-link-address',url.href);
    address.dir='ltr';
    const status=element('p','muted pdf-link-connectivity');
    status.setAttribute('role','status');
    const cancel=button(local(['取消','Cancel']),()=>app.popups.close(true),undefined,'pdf-link-cancel');
    const open=button(local(['打开外部链接','Open external link']),()=>{
      if (!navigator.onLine && url.protocol!=='mailto:') return;
      app.popups.close(true);
      window.open(url.href,'_blank','noopener,noreferrer');
    },undefined,'primary-button');
    const actions=element('div','pdf-link-confirmation-actions');
    actions.append(cancel,open);
    panel.append(element('strong','',title),address,status,actions);
    const events=new AbortController();
    const sync=()=>{
      open.disabled=!navigator.onLine && url.protocol!=='mailto:';
      status.hidden=!open.disabled;
      status.textContent=open.disabled ? local(['当前处于离线状态。','This device is offline.']) : '';
    };
    sync();
    for (const event of ['online','offline']) window.addEventListener(event,sync,{signal:events.signal});
    let close: (()=>void) | undefined;
    const closeOnAbort=()=>close?.();
    close=app.popups.open(anchor,panel,true,false,'bottom',()=>{
      events.abort();
      signal.removeEventListener('abort',closeOnAbort);
    });
    if (!events.signal.aborted) signal.addEventListener('abort',closeOnAbort,{once:true});
  }
  const context=options.context;
  const previewText = options.previewText;
  const inlineText = options.editing && options.editText && previewText && snapshot.pdfCertifiedAnnotationsOnly !== true
    ? createPdfInlineTextEditor({
      signal, viewport, ...(context !== undefined && { context }), local, ...optionalField('draftChanged', options.draftChanged), refresh:refreshContext,...optionalField('chooseReplacementFont', options.chooseReplacementFont),probe:async (change,signal)=>{await previewText(change,signal)},
      style:text=>options.picked?.({page:current,text}),
      afterPointer:event=>{
        if(event.button!==0 || !editingText() || !(event.target instanceof Element)
          || event.target.closest(separateControl) || viewport.matches('[data-pdf-pan],[data-pdf-drawing]'))return;
        const stage=event.target.closest<HTMLElement>('.pdf-stage');
        const slot=slots[Number(stage?.dataset.page)-1];
        if(!slot)return;
        const point=pointOnPage(slot,event.clientX,event.clientY);
        const page=list(slot.snapshot?.pages)[0];
        if(glyphAt(slot,point) || annotationAtPoint(page,point))return;
        const image=imageAtPoint(slot,page,point);
        if(image && !graphicAboveImage(slot,page,point,image)) return {page:slot.number,image};
        return undefined;
      },
      edit: options.editText, label: local(['编辑 PDF 文字', 'Edit PDF text']),
      displayUnit:()=>pdfGeometryPreferences(app).unit,
      project: async (change, cancellation) => {
        const slot = slots[change.pageNumber - 1];
        if (!slot) throw new Error(app.tr('pdfPageUnavailable'));
        const data = await previewText(change, cancellation);
        const ratio = window.devicePixelRatio;
        const scale = pdfRasterPreviewScale(slot, rasterScale(slot), ratio);
        const {canvas,page}=await paintPdfPageProjection(app, data, scale, ratio, resource => options.asset(resource, cancellation), cancellation);
        return {canvas,page:pdfInlinePage(page)};
      },
    }) : undefined;
  const writeFreeText=options.writeFreeText;
  const freeText=options.editing && writeFreeText
    ? createPdfFreeTextEditor(viewport,signal,local,error=>app.alert(error),options.draftChanged) : undefined;
  const visible = new Set<Page>();
  const commentPopups=pdfCommentPopups(app,viewport,signal,options.commentPopups ?? new Map<string, boolean>(),Boolean(options.editing),
    ()=>activeTool()==='annotation');
  const pages = element('div', 'pdf-pages');
  const initial = list(snapshot.pages)[0];
  const sizes = list(snapshot.pageSizes);
  if (!sizes.length && initial) sizes.push(initial);
  const slots = sizes.map((info, index): Page => {
    const stage = element('div', 'pdf-stage');
    const surface = element('div', 'pdf-surface');
    const width = value(info.width) || 700;
    const height = value(info.height) || 900;
    stage.style.aspectRatio = width + ' / ' + height;
    stage.dataset.page = String(index + 1);
    stage.append(surface);
    return { number: index + 1, width, height, stage, surface, scale: 1, top: 0, info,
      ...((value(initial?.pageNumber) === index + 1) && { snapshot }) };
  });
  let ocrRegion: { page: number; bounds: PdfCropBox; lowConfidence?:boolean; overlaps?:PdfCropBox[] } | undefined;
  if (!slots.length) {
    viewport.append(element('div', 'editor-empty muted', app.tr('pdfPageUnavailable')));
    return;
  }
  const clampPage = (number: number) => Math.min(slots.length, Math.max(1, Math.floor(number) || 1));
  let crop: (ReturnType<typeof showPdfPageCrop> & { page:number }) | undefined;
  let current = clampPage(options.restore?.page ?? options.page);
  let searchPages = new Map<number, { match:Fields; index:number }[]>();
  let activeSearch = -1;
  const searchPaint = new Map<Page, Range[]>();
  const searchHighlight = 'mokrew-pdf-find';
  function clearPageSearch(slot: Page): void {
    for (const range of searchPaint.get(slot) ?? []) CSS.highlights.get(searchHighlight)?.delete(range);
    searchPaint.delete(slot);
    slot.stage.querySelector('.pdf-active-search')?.remove();
    delete slot.stage.dataset.pdfSearchHits;
  }
  function paintPageSearch(slot:Page): Range | undefined {
    clearPageSearch(slot);
    if (slot.stage.hidden) return;
    const hits=searchPages.get(slot.number);
    const layer=slot.surface.querySelector('.pdf-text');
    if (!hits?.length || !layer) return;
    let highlight=CSS.highlights.get(searchHighlight);
    if (!highlight) CSS.highlights.set(searchHighlight,highlight=new Highlight());
    const runs=new Map(Array.from(layer.querySelectorAll<HTMLElement>('[data-pdf-search-run]'),
      node=>[Number(node.dataset.pdfSearchRun),node.firstChild]));
    const ranges:Range[]=[];
    let active:Range|undefined;
    for (const {match,index} of hits) {
      const positions=match.range;
      if (!isBox(positions) || !positions.every(Number.isSafeInteger)) continue;
      const [first,start,last,end]=positions;
      const from=runs.get(first),to=runs.get(last);
      if (!(from instanceof Text) || !(to instanceof Text) || start<0 || end<0 || start>from.length || end>to.length) continue;
      const range=document.createRange();
      range.setStart(from,start);
      range.setEnd(to,end);
      if (range.collapsed) continue;
      highlight.add(range);
      ranges.push(range);
      if (index===activeSearch) active=range;
    }
    slot.stage.dataset.pdfSearchHits=String(ranges.length);
    searchPaint.set(slot,ranges);
    if (active) {
      const paper=slot.stage.getBoundingClientRect();
      const outline=element('div','pdf-active-search');
      outline.setAttribute('aria-hidden','true');
      for (const rect of active.getClientRects()) {
        if (!rect.height || !rect.width) continue;
        const part=element('i');
        part.style.left=(rect.left-paper.left)/paper.width*100+'%';
        part.style.top=(rect.top-paper.top)/paper.height*100+'%';
        part.style.width=rect.width/paper.width*100+'%';
        part.style.height=rect.height/paper.height*100+'%';
        outline.append(part);
      }
      slot.stage.append(outline);
    }
    return active;
  }
  function setSearchMatches(matches:Fields[], active:number): void {
    const changed = new Set([...searchPaint.keys()]);
    activeSearch=active;
    searchPages=new Map<number, { match: Fields; index: number; }[]>();
    for (const [index, match] of matches.entries()) {
      const slot=slots[value(match.page)-1];
      if (!slot) continue;
      const page=searchPages.get(slot.number) ?? [];
      page.push({match,index});
      searchPages.set(slot.number,page);
      if (visible.has(slot)) changed.add(slot);
    }
    for(const slot of changed) paintPageSearch(slot);
  }
  const modeKey = options.storage + ':mode';
  const coverKey = options.storage + ':cover';
  const preferences = object(snapshot.viewerPreferences);
  const rightToLeft = preferences.direction === 'R2L';
  const layout = stringValue(preferences.pageLayout);
  const initialMode: PdfMode = layout.startsWith('TwoColumn') ? 'spreadContinuous' : layout.startsWith('TwoPage') ? 'spread'
    : preferences.pageLayoutSpecified === true && layout === 'SinglePage' ? 'single' : 'continuous';
  const savedMode = localStorage.getItem(modeKey);
  let mode: PdfMode = options.restore?.mode ?? (savedMode === 'continuous' || savedMode === 'single'
    || savedMode === 'spread' || savedMode === 'spreadContinuous' ? savedMode : initialMode);
  const savedCover = localStorage.getItem(coverKey);
  let cover = options.restore?.cover ?? (savedCover !== null ? savedCover === 'true'
    : layout.startsWith('Two') && layout.endsWith(rightToLeft ? 'Left' : 'Right'));
  const rows: PageRow[] = [];
  const rowByPage: number[] = [];
  pages.dataset.direction = rightToLeft ? 'R2L' : 'L2R';
  pages.style.setProperty('--pdf-spread-gap', spreadGap + 'px');
  const stored: { scale?: Scale; page?: number; offset?: number; inline?: number; rotation?: number } = {};
  try {
    const saved:unknown=JSON.parse(localStorage.getItem(options.storage) || '{}');
    if(isObject(saved)){
      const {scale,page,offset,inline,rotation}=saved;
      if(scale==='page'||scale==='width'||finite(scale))stored.scale=scale;
      if(finite(page))stored.page=page;
      if(finite(offset))stored.offset=offset;
      if(finite(inline))stored.inline=inline;
      if(finite(rotation))stored.rotation=rotation;
    }
  } catch { /* Use default fit. */ }
  let scaleMode: Scale = options.restore?.scale ?? (stored.scale === 'page' || typeof stored.scale === 'number' ? stored.scale : 'width');
  let viewRotation = options.restore?.rotation ?? 0;
  const zoomPercent = () => itemAt(slots, current - 1).scale / pixelsPerPoint * 100;
  let queue = 0;
  let displayDensity=window.devicePixelRatio;
  let frame = 0;
  let mounted = false;
  let presenting = false;
  const speedKey = options.storage + ':scroll-speed';
  const speeds = [30, 60, 120, 240];
  const savedSpeed = Number(localStorage.getItem(speedKey));
  let scrollSpeed = speeds.includes(savedSpeed) ? savedSpeed : 60;
  let scrolling = false;
  let scrollFrame = 0;
  let scrollTime = 0;
  let scrollRemainder = 0;
  const rememberedOffset = stored.page === current && typeof stored.offset === 'number'
    ? Math.min(1, Math.max(0, stored.offset)) : 0;
  let viewedOffset = options.restore?.offset ?? rememberedOffset;
  let viewedInline = options.restore?.inline ?? (typeof stored.inline === 'number' && Number.isFinite(stored.inline) ? clampOffset(stored.inline) : .5);
  let appliedScroll: { top: number; left: number } | undefined;
  let measuredWidth = 0;
  let measuredHeight = 0;
  const labels = new Map(list(snapshot.pageLabels).map(item => [value(item.pageNumber), stringValue(item.label)]));
  const reviewStates=pdfReviewStates(list(snapshot.annotationIndex));
  const classicModels = new Map(list(snapshot.annotationIndex).filter(item=>item.subtype==='3D')
    .map(item=>[stringValue(item.id),object(item.specialized)]));
  const history: PdfViewLocation[] = [];
  const forward: PdfViewLocation[] = [];
  const pager = createPageControls(app,slots.length,jumpWithHistory,changeMode,app.tr('page'),turn,{
    restoreInvalidPage:true,
    invalidPage:()=>app.alert(local(['请输入 1 至 '+slots.length+' 的整数页码。','Enter a whole page number from 1 to '+slots.length+'.'])),
  });
  const firstPage=button(local(['首页','First page']),()=>jumpWithHistory(1),'chevrons-left');
  const lastPage=button(local(['末页','Last page']),()=>jumpWithHistory(slots.length),'chevrons-right');
  pager.bar.prepend(firstPage);
  pager.modes.before(lastPage);
  const toggleScroll=button(local(['连续滚动','Continuous scrolling']),()=>changeMode(
    paired() ? paged() ? 'spreadContinuous' : 'spread' : paged() ? 'continuous' : 'single'),'rows-3');
  const spread = button(local(['对页', 'Facing pages']), () => changeMode(
    paired() ? paged() ? 'single' : 'continuous' : paged() ? 'spread' : 'spreadContinuous'), 'book-open');
  const spreadContinuous = button(local(['对页连续', 'Continuous facing pages']), () => changeMode('spreadContinuous'), 'panels-top-left');
  const coverControl = button(local(['独立封面', 'Separate cover']), () => {
    const anchor = readingAnchor();
    cover = !cover;
    localStorage.setItem(coverKey, String(cover));
    arrangePages();
    resize(anchor);
  }, 'book');
  pager.modes.append(spread, spreadContinuous,toggleScroll,coverControl);
  const zoomInput = input(app.tr('zoomLevel'), '');
  zoomInput.dataset.zoom = '';
  zoomInput.inputMode = 'decimal';
  zoomInput.classList.add('pdf-zoom-input');
  const zoomRange = local(['缩放范围为 25% 至 400%', 'Zoom range is 25% to 400%']);
  zoomInput.setAttribute('aria-description',zoomRange);
  zoomInput.title=zoomRange;
  const smaller = button(app.tr('zoomOut'), () => zoom(zoomPercent() - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => zoom(zoomPercent() + 10), 'plus');
  const fitWidth = button(app.tr('fitWidth'), () => zoom('width'), 'move-horizontal');
  const fitPage = button(app.tr('fitPage'), () => zoom('page'), 'maximize-2');
  const actualSize = button(app.tr('actualSize'), () => zoom(100), 'ratio');
  const areaZoom = button(local(['区域缩放', 'Zoom region']), () => {
    if (viewport.dataset.pdfDrawing === 'zoom-area') { drawAnnotation.cancel(); return }
    const wasPanning=viewport.hasAttribute('data-pdf-pan') && !temporaryHand;
    if (viewport.hasAttribute('data-pdf-pan')) hand.click();
    areaZoom.setAttribute('aria-pressed', 'true');
    drawAnnotation('zoom-area', ({ page, points }) => {
      const slot = slots[page - 1];
      if (!slot) return;
      const origin=points[0], last=points.at(-1);
      if(!origin || !last)return;
      const first = screenPoint(slot, origin.x, origin.y);
      const end = screenPoint(slot, last.x, last.y);
      const paper = paperSize(slot);
      const width = Math.abs(first.x - end.x) * paper.width;
      const height = Math.abs(first.y - end.y) * paper.height;
      const scale = percent(Math.min((viewport.clientWidth - 24) / width, (viewport.clientHeight - 24) / height) / pixelsPerPoint * 100);
      const offset = (first.y + end.y) / 2 - viewport.clientHeight / (paper.height * pixelsPerPoint * scale / 100) / 2;
      scaleMode = scale;
      resize({ page, offset: clampOffset(offset), inline: (first.x + end.x) / 2 });
    }, undefined, () => {
      areaZoom.setAttribute('aria-pressed', 'false');
      if (wasPanning && !signal.aborted && !viewport.hasAttribute('data-pdf-pan')) hand.click();
    });
  }, 'scan');
  areaZoom.setAttribute('aria-pressed', 'false');
  const zoomTools = element('div', 'page-controls');
  zoomTools.append(smaller, zoomInput, larger, fitWidth, fitPage, actualSize, areaZoom);
  let temporaryHand=false;
  function setHand(enabled:boolean,temporary=false):void {
    temporaryHand=enabled && temporary;
    if (!enabled) finishPan();
    viewport.toggleAttribute('data-pdf-pan',enabled);
    hand.setAttribute('aria-pressed',String(enabled));
    syncPointerTools();
  }
  const hand = button(local(['拖动画布', 'Pan pages']), () => {
    const enabled = !viewport.hasAttribute('data-pdf-pan');
    if (enabled) drawAnnotation.cancel();
    setHand(enabled);
  }, 'hand');
  hand.setAttribute('aria-pressed', 'false');
  hand.setAttribute('aria-keyshortcuts','Space');
  viewport.addEventListener('keydown',event=>{
    if (event.defaultPrevented || event.code!=='Space' || event.isComposing || event.ctrlKey || event.metaKey || event.altKey
      || viewport.hasAttribute('data-pdf-drawing') || viewport.hasAttribute('data-pdf-cropping') || viewport.hasAttribute('data-pdf-markup')
      || event.target instanceof Element && event.target.closest('input,textarea,select,button,a,[contenteditable]')) return;
    event.preventDefault();
    if (!event.repeat && !viewport.hasAttribute('data-pdf-pan')) setHand(true,true);
  },{signal});
  function clearTemporaryHand():void {
    if (temporaryHand) {
      setHand(false);
      viewport.removeAttribute('data-pdf-panning');
    }
  }
  window.addEventListener('keyup',event=>{
    if (event.code==='Space') clearTemporaryHand();
  },{signal});
  window.addEventListener('blur',clearTemporaryHand,{signal});
  const rotateLeft = button(local(['逆时针旋转视图', 'Rotate view left']), () => rotateView(-90), 'rotate-ccw');
  const rotateRight = button(local(['顺时针旋转视图', 'Rotate view right']), () => rotateView(90), 'rotate-cw');
  function describeRotation(){
    const caption=local(['临时视图 '+viewRotation+'°，关闭后复位。写入文件请在页面工具中旋转选中页。',
      'Temporary view '+viewRotation+'°. Resets on close. To write the rotation, use Rotate selected pages.']);
    for(const control of [rotateLeft,rotateRight]) {
      control.title=caption;control.setAttribute('aria-description',caption);
    }
    viewport.dataset.pdfViewRotation=String(viewRotation);
  }
  describeRotation();
  zoomTools.append(hand, rotateLeft, rotateRight);
  if(options.capturePage)zoomTools.append(button(local(['页面截图','Capture page region']),options.capturePage,'scan'));
  toolbar.append(pager.bar);
  if (!options.editing) {
    const count = list(snapshot.annotationIndex).filter(item => item.subtype === 'Redact').length;
    if (count) {
      const pending = element('span', 'pdf-pending-redactions',
        local(['待遮盖 '+count+' 处，原文仍可读取', count+' pending redactions · source still readable']));
      pending.setAttribute('role', 'status');
      toolbar.append(pending);
    }
  }
  toolbar.append(zoomTools);
  const navTools = element('div', 'page-controls pdf-navigation-tools');
  const back = button(local(['返回上一位置', 'Go back']), () => restoreLocation(history, forward), 'undo-2');
  const ahead = button(local(['前往下一位置', 'Go forward']), () => restoreLocation(forward, history), 'redo-2');
  back.disabled = ahead.disabled = true;
  if (labels.size) {
    const labelTitle = local(['按页标签跳转', 'Go to page label']);
    const label = button(labelTitle, event => {
      if(!(event.currentTarget instanceof HTMLElement))return;
      app.form(event.currentTarget, [{ id: 'page', label: labelTitle, value: String(current),
        options: [...labels].map(([page, label]) => ({ value: String(page), label: label ? label + ' · ' + page : String(page) })) }],
      values => follow({ pageNumber: Number(values.page) }));
    }, undefined, 'pdf-current-label');
    label.dataset.hint = labelTitle;
    label.dataset.pdfPageLabel = '';
    label.textContent = labels.get(current) || String(current);
    pager.modes.before(label);
  }
  const bookmarks = pdfBookmarks(snapshot.outline);
  function captureDestination() {
    const {page,offset}=readingAnchor(),slot=itemAt(slots, page-1);
    const paper=slot.stage.getBoundingClientRect();
    const left=clampOffset((viewport.getBoundingClientRect().left-paper.left)/Math.max(1,paper.width));
    const {x,y}=nativePaperPoint(slot,left,offset);
    return {pageNumber:page,view:{x,y,zoom:zoomPercent()/100}};
  }
  const setBookmarkPage = options.bookmarks && bookmarks.length
    ? mountPdfBookmarkPane(app,options.bookmarks.pane,bookmarks,slots.length,options.bookmarks.expanded,follow,signal,
      options.bookmarks.edit ? {apply:options.bookmarks.edit,destination:captureDestination} : undefined)
    : undefined;
  if (bookmarks.length) navTools.append(button(local(['书签', 'Bookmarks']), event => {
    if(!(event.currentTarget instanceof HTMLElement))return;
    app.popups.menu(event.currentTarget, outlines(bookmarks));
  }, 'book-open'));
  const named = list(snapshot.namedDestinations).map(item=>({...pdfViewTarget(item),name:stringValue(item.name)}));
  const editDestination=options.bookmarks?.edit;
  if (named.length || editDestination) navTools.append(button(local(['命名目标', 'Named destinations']), event => {
    if(!(event.currentTarget instanceof HTMLElement))return;
    const anchor=event.currentTarget.getBoundingClientRect();
    const destinations=named.map(item=>({value:item.name,label:item.name}));
    const manage=(action:'add'|'move'|'rename'|'remove')=>{
      if (!editDestination) return;
      const {pageNumber,view:{x,y,zoom}}=captureDestination();
      const location={pageNumber,fit:'XYZ',parameters:[x,y,zoom]};
      app.form(anchor,[
        ...(action==='add' ? [] : [{id:'target',label:local(['命名目标','Named destination']),
          value:destinations[0]?.value ?? '',options:destinations}]),
        ...(action==='add' || action==='rename' ? [{id:'name',label:local(['目标名称','Destination name']),value:''}] : []),
      ],values=>{
        const name=values.name?.trim() ?? '',destinationName=values.target ?? '';
        if (action==='add' || action==='rename') {
          if (!name || destinations.some(item=>item.value===name)) throw new Error(local(['请输入未使用的名称。','Enter an unused name.']));
        }
        return editDestination(action==='add' ? {operation:'addNamedDestination',name,...location}
          : action==='remove' ? {operation:'deleteNamedDestination',destinationName}
          : {operation:'updateNamedDestination',destinationName,...(action==='move' ? location : {name})});
      });
    };
    app.popups.menu(anchor,[
      ...(editDestination ? [
        {label:local(['新建命名目标','New named destination']),run:()=>manage('add')},
        {label:local(['更新到当前位置','Update to current position']),disabled:!named.length,run:()=>manage('move')},
        {label:local(['重命名目标','Rename destination']),disabled:!named.length,run:()=>manage('rename')},
        {label:local(['删除命名目标','Delete named destination']),disabled:!named.length,run:()=>manage('remove')},
      ]:[]),
      ...named.map(item=>({label:item.name,disabled:!item.pageNumber,run:()=>follow(item)})),
    ]);
  }, 'signpost'));
  const restrictedReading=object(snapshot.pdfAccess).copy===false;
  if (!restrictedReading || object(snapshot.pdfAccess).assistive===true) {
    const accessible=button(local(['辅助阅读','Accessible reading']),()=>showPdfAccessibleReading(app,accessible,current,slots.length,
      (page,cancel)=>options.read(page,cancel,false,undefined,undefined,undefined,true),
      signal,jumpWithHistory,restrictedReading),'book-open-text');
    accessible.setAttribute('aria-haspopup','dialog');
    navTools.append(accessible);
  }
  navTools.append(back, ahead);
  toolbar.append(navTools);
  const fields = list(snapshot.formFields);
  const writableForm = object(snapshot.pdfAccess).form !== false;
  const indexedWidgets = new Map(fields.flatMap(field => list(field.widgets)
    .map(widget => [stringValue(widget.id), { field, widget }] as const)));
  const widgetPositions = new Map(list(snapshot.annotationTabOrders).flatMap(order => list(order.entries)
    .map((entry, index) => [stringValue(entry.id), index] as const)));
  const widgetPosition = (id: string) => widgetPositions.get(id) ?? Infinity;
  const fieldTabOrder = [...indexedWidgets].filter(([, linked]) => editablePdfField(linked.field)
    && !(value(linked.widget.flags) & (2 | 32))).sort(([a, left], [b, right]) =>
    value(left.widget.pageNumber) - value(right.widget.pageNumber) || widgetPosition(a) - widgetPosition(b));
  let focusedWidget: ReturnType<typeof pdfPageFormWidget>;
  const canHighlight = writableForm && fields.some(field => field.terminal && !(value(field.flags) & 1) && list(field.widgets).length);
  let highlightFields = canHighlight && localStorage.getItem(options.storage + ':highlight-fields') === 'true';
  const fieldTools = element('div', 'page-controls');
  const highlighter = button(local(['高亮表单域', 'Highlight form fields']), () => {
    highlightFields = !highlightFields;
    highlighter.setAttribute('aria-pressed', String(highlightFields));
    viewport.toggleAttribute('data-pdf-highlight-fields', highlightFields);
    localStorage.setItem(options.storage + ':highlight-fields', String(highlightFields));
  }, 'list-checks');
  if (canHighlight) {
    highlighter.setAttribute('aria-pressed', String(highlightFields));
    viewport.toggleAttribute('data-pdf-highlight-fields', highlightFields);
    fieldTools.append(highlighter);
    toolbar.append(fieldTools);
  }
  const typeKey=options.storage+':type-to-edit';
  let typeToEdit=localStorage.getItem(typeKey)==='true';
  if (inlineText) {
    const key = options.storage + ':text-boundaries';
    const bounds = button(local(['显示文字边界', 'Show text boundaries']), () => {
      const visible = viewport.toggleAttribute('data-pdf-text-boundaries');
      bounds.setAttribute('aria-pressed', String(visible));
      localStorage.setItem(key, String(visible));
      refreshContext();
    }, 'scan-text');
    const enabled = localStorage.getItem(key) === 'true';
    bounds.dataset.pdfBoundaries='';
    bounds.setAttribute('aria-pressed', String(enabled));
    viewport.toggleAttribute('data-pdf-text-boundaries', enabled);
    fieldTools.append(bounds);
    if (!fieldTools.isConnected) toolbar.append(fieldTools);
    signal.addEventListener('abort', () => viewport.removeAttribute('data-pdf-text-boundaries'), { once: true });
  }
  viewport.dataset.pdfTool = activeTool();
  viewport.toggleAttribute('data-pdf-text-only',textOnly());
  signal.addEventListener('abort', () => { delete viewport.dataset.pdfTool;viewport.removeAttribute('data-pdf-text-only') }, { once: true });
  const playback = element('div', 'page-controls');
  const presentationControl = button(local(['全屏放映', 'Full-screen presentation']), present, 'presentation');
  let scrollOrigin: PdfViewLocation | undefined;
  let focusOrigin: PdfViewLocation | undefined;
  const autoScroll = button(local(['自动滚动', 'Auto-scroll']), () => {
    if (canScroll()) advanceScroll();
    scrollOrigin = scrolling ? undefined : location();
    scrolling = !scrolling;
    syncPlayback();
  }, 'play');
  const scrollRate = button(local(['滚动速度', 'Scroll speed']), event => {
    if(!(event.currentTarget instanceof HTMLElement))return;
    app.popups.menu(event.currentTarget, speeds.map(speed => ({
      label: `${speed} ${local(['像素/秒', 'px/s'])}`, ...(speed === scrollSpeed ? { icon: 'check' } : {}), run: () => {
        if (canScroll()) advanceScroll();
        scrollSpeed = speed;
        localStorage.setItem(speedKey, String(speed));
      },
    })));
  }, 'gauge');
  const focusMode = button(local(['专注阅读','Focus reading']), () => {
    if (focusOrigin || presenting) return;
    focusOrigin = location();
    scrolling = false;
    scrollOrigin = undefined;
    syncPlayback();
    viewport.append(exitFocus);
    void viewport.requestFullscreen().then(() => {
      if (!signal.aborted) viewport.focus({preventScroll:true});
    }).catch((error: unknown) => {
      focusOrigin = undefined;
      exitFocus.remove();
      if (!signal.aborted) app.alert(error);
    });
  }, 'book-open');
  const exitFocus = button(local(['退出专注阅读','Exit focus reading']), () => {
    if (document.fullscreenElement === viewport) void document.exitFullscreen();
  }, 'x');
  exitFocus.classList.add('pdf-exit-focus');
  document.addEventListener('fullscreenchange', () => {
    if (!focusOrigin || document.fullscreenElement === viewport) return;
    const origin = focusOrigin;
    focusOrigin = undefined;
    exitFocus.remove();
    requestAnimationFrame(() => {
      if (signal.aborted) return;
      restoreLocation([origin], []);
      focusMode.focus({preventScroll:true});
    });
  }, {signal});
  signal.addEventListener('abort', () => {
    exitFocus.remove();
    if (focusOrigin && document.fullscreenElement === viewport) void document.exitFullscreen();
  }, {once:true});
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented || presenting || !viewport.isConnected || document.querySelector('dialog[open]')) return;
    if (focusOrigin && document.fullscreenElement === viewport) {
      event.preventDefault();
      exitFocus.click();
    } else if (scrolling && scrollOrigin) {
      event.preventDefault();
      scrolling = false;
      syncPlayback();
      restoreLocation([scrollOrigin], []);
      scrollOrigin = undefined;
    }
  }, {signal});
  function describePlayback(tool:HTMLButtonElement, text:string):void {
    tool.title = tool.dataset.hint = tool.getAttribute('aria-label')+' · '+text;
    tool.setAttribute('aria-description',text);
  }
  describePlayback(focusMode,local(['隐藏工具，手动翻页。退出返回原位置','Hide tools and turn pages manually. Exit to return']));
  describePlayback(autoScroll,local(['保留工具，连续自动滚动。再次点击暂停，Esc 返回原位置','Keep tools and scroll automatically. Click to pause or Esc to return']));
  describePlayback(presentationControl,local(['隐藏工具，按页面停留时间自动翻页或手动翻页','Hide tools. Advance manually or by page duration']));
  if (!options.editing) playback.append(focusMode);
  playback.append(presentationControl, autoScroll, scrollRate);
  toolbar.append(playback);
  // Focusing a toolbar input can collapse the selection before the change event.
  function visibleTextAnchor() {
    const selection = window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !viewport.contains(selection.focusNode)) return;
    const view = viewport.getBoundingClientRect();
    const slot = slots.find(page=>page.stage.contains(selection.focusNode));
    if (!slot || slot.stage.hidden) return;
    const rects = Array.from(selection.getRangeAt(0).getClientRects());
    if (selection.direction==='forward') rects.reverse();
    const paper = slot.stage.getBoundingClientRect();
    for (const rect of rects) {
      const left = Math.max(rect.left,view.left,paper.left), right = Math.min(rect.right,view.right,paper.right);
      const top = Math.max(rect.top,view.top,paper.top), bottom = Math.min(rect.bottom,view.bottom,paper.bottom);
      if (right>left && bottom>top) return {slot, x: (left+right)/2, y: (top+bottom)/2};
    }
    return undefined;
  }
  let inputAnchor: ReturnType<typeof visibleTextAnchor>;
  zoomInput.addEventListener('pointerdown',()=>{ inputAnchor=visibleTextAnchor() });
  zoomInput.addEventListener('focus',()=>{ inputAnchor??=visibleTextAnchor() });
  zoomInput.addEventListener('change', () => {
    const raw = zoomInput.value.trim().replace(/[%％]$/u,'').trim();
    const amount = /^(?:\d+(?:\.\d*)?|\.\d+)$/u.test(raw) ? Number(raw) : NaN;
    if (Number.isFinite(amount) && amount > 0) zoom(amount);
    if (!Number.isFinite(amount) || amount!==percent(amount)) app.alert(zoomRange);
    zoomInput.value = displayedZoom() + '%';
  });
  zoomInput.addEventListener('blur',()=>{ inputAnchor=undefined; zoomInput.value=displayedZoom()+'%' });
  zoomInput.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key==='Escape') {
      event.preventDefault();
      event.stopPropagation();
      zoomInput.value=displayedZoom()+'%';
      zoomInput.blur();
    } else if (event.key === 'Enter') { event.preventDefault(); zoomInput.blur() }
  });
  function displayedZoom() { return Number(zoomPercent().toFixed(2)) }

  function controls(): void {
    setBookmarkPage?.(current);
    if (crop?.page !== current) crop?.close();
    else crop?.refresh();
    pager.update(current, mode==='spread' || mode==='spreadContinuous' ? undefined : mode);
    spread.setAttribute('aria-pressed', String(paired()));
    spreadContinuous.setAttribute('aria-pressed', String(mode === 'spreadContinuous'));
    coverControl.setAttribute('aria-pressed', String(cover));
    coverControl.hidden = !paired();
    const currentZoom = displayedZoom();
    if (document.activeElement !== zoomInput) zoomInput.value = currentZoom + '%';
    smaller.disabled = currentZoom <= 25;
    larger.disabled = currentZoom >= 400;
    fitWidth.setAttribute('aria-pressed', String(scaleMode === 'width'));
    fitPage.setAttribute('aria-pressed', String(scaleMode === 'page'));
    actualSize.setAttribute('aria-pressed', String(scaleMode === 100));
    firstPage.disabled=current===1;
    lastPage.disabled=current===slots.length;
    toggleScroll.setAttribute('aria-pressed',String(!paged()));
    pager.modes.dataset.layout=paired() ? 'facing' : 'single';
    const badge = pager.bar.querySelector('[data-pdf-page-label]');
    if (badge) badge.textContent = labels.get(current) || String(current);
    options.status?.(current, slots.length, labels.get(current) || '', currentZoom);
    options.readingQuality?.(pdfInferredReadingQuality(list(slots[current-1]?.snapshot?.pages)[0] ?? {}));
    back.disabled = !history.length;
    ahead.disabled = !forward.length;
    if (options.navigation) for (const thumb of options.navigation.querySelectorAll<HTMLElement>('[data-office-pdf-page]')) {
      if (Number(thumb.dataset.officePdfPage) === current) thumb.setAttribute('aria-current', 'page');
      else thumb.removeAttribute('aria-current');
    }
    syncPlayback();
  }
  function remember(offset: number, inline: number): void {
    viewedOffset = offset;
    viewedInline = inline;
    options.select(current);
    localStorage.setItem(options.storage, JSON.stringify({ page: current, offset, inline, scale: scaleMode }));
  }
  function position(): { page: number; offset: number } {
    if (paged()) {
      const slot = itemAt(slots, current - 1);
      return { page: current, offset: Math.min(1, viewport.scrollTop / Math.max(1, slot.stage.clientHeight)) };
    }
    const bottom = viewport.scrollHeight - viewport.clientHeight;
    const top = viewport.scrollTop + 8;
    let left = 0;
    let right = rows.length - 1;
    while (left < right) {
      const middle = Math.ceil((left + right) / 2);
      if (itemAt(rows, middle).top <= top) left = middle;
      else right = middle - 1;
    }
    const atEnd = bottom > 0 && viewport.scrollTop >= bottom - 1;
    const index = atEnd ? rows.length - 1 : left;
    const row = itemAt(rows, index);
    const slot = rowByPage[current - 1] === index ? itemAt(slots, current - 1) : itemAt(row.members, atEnd ? row.members.length - 1 : 0);
    return { page: slot.number, offset: Math.max(0, Math.min(1, (top - slot.top) / Math.max(1, slot.stage.clientHeight))) };
  }
  function moved(): void {
    if (!mounted || presenting) return;
    // Scrollbars may change twice during a zoom burst, before ResizeObserver
    // runs. Tile visibility always depends on the current viewport rectangle.
    refreshTiles();
    if (viewport.clientWidth !== measuredWidth || viewport.clientHeight !== measuredHeight) return;
    if (appliedScroll !== undefined) {
      const atTarget = Math.abs(viewport.scrollTop - appliedScroll.top) < 1
        && Math.abs(viewport.scrollLeft - appliedScroll.left) < 1;
      appliedScroll = undefined;
      if (atTarget) return;
    }
    const anchor = position();
    current = anchor.page;
    if (ocrRegion && ocrRegion.page!==current) clearOcrRegion();
    const selected = itemAt(slots, current - 1).stage.getBoundingClientRect();
    const middle = viewport.getBoundingClientRect().left + viewport.clientWidth / 2;
    remember(anchor.offset, selected.width ? clampOffset((middle - selected.left) / selected.width) : viewedInline);
    controls();
  }
  function paired(): boolean { return mode === 'spread' || mode === 'spreadContinuous' }
  function paged(): boolean { return mode === 'single' || mode === 'spread' }
  function turn(page: number, step: number): number {
    if (!paired()) return page + step;
    return rows[itemAt(rowByPage, page - 1) + step]?.members[0]?.number ?? (step < 0 ? 0 : slots.length + 1);
  }
  function arrangePages(): void {
    rows.length = 0;
    rowByPage.length = 0;
    const fragment = document.createDocumentFragment();
    for (let index = 0; index < slots.length;) {
      const first = paired() && cover && index === 0;
      const members = slots.slice(index, index + (paired() && !first ? 2 : 1));
      const node = element('div', 'pdf-reader-row');
      const spacer = paired() && members.length === 1 ? element('div') : undefined;
      if (first && spacer) node.append(spacer);
      for (const page of members) {
        node.append(page.stage);
        rowByPage[page.number - 1] = rows.length;
      }
      if (!first && spacer) node.append(spacer);
      rows.push({ node, members, ...(spacer !== undefined && { spacer }), top: 0 });
      fragment.append(node);
      index += members.length;
    }
    pages.replaceChildren(fragment);
    showPages();
  }
  function changeMode(next: PdfMode): void {
    if (next === mode) return;
    const anchor = readingAnchor();
    mode = next;
    localStorage.setItem(modeKey, mode);
    arrangePages();
    resize(anchor);
  }
  function showPages(): void {
    const selected = rowByPage[current - 1];
    const paginating = paged();
    for (const [index, row] of rows.entries()) {
      row.node.hidden = paginating && index !== selected;
      for (const page of row.members) {
        page.stage.hidden = row.node.hidden;
        if (page.stage.hidden && (visible.has(page) || page.render)) releasePage(page);
        else if (paginating && !page.stage.hidden) visible.add(page);
      }
    }
  }
  function jump(number: number, offset = 0, inline = viewedInline): void {
    current = clampPage(number);
    if (ocrRegion && ocrRegion.page!==current) clearOcrRegion();
    const page = itemAt(slots, current - 1);
    if (paged()) showPages();
    viewport.scrollTop = Math.ceil((paged() ? 0 : page.top - 8) + page.stage.clientHeight * offset);
    const paper = page.stage.getBoundingClientRect();
    const view = viewport.getBoundingClientRect();
    viewport.scrollLeft += paper.left + inline * paper.width - view.left - viewport.clientWidth / 2;
    appliedScroll = { top: viewport.scrollTop, left: viewport.scrollLeft };
    controls();
    remember(offset, inline);
    refreshTiles();
    if (paged()) pump();
  }
  function rasterScale(slot: Page): number {
    return Math.round(Math.max(1, slot.scale) * 4) / 4;
  }
  function refreshTiles(): void {
    for (const slot of visible) slot.tiles?.refresh(viewRotation);
  }
  function paperSize(page: Page): { width: number; height: number } {
    return viewRotation % 180 ? { width: page.height, height: page.width } : page;
  }
  function turned(x: number, y: number, rotation: number): { x: number; y: number } {
    if (rotation === 90) return { x: 1 - y, y: x };
    if (rotation === 180) return { x: 1 - x, y: 1 - y };
    if (rotation === 270) return { x: y, y: 1 - x };
    return { x, y };
  }
  function rotateView(change: number): void {
    const anchor = readingAnchor();
    const updated = turned(anchor.inline, anchor.offset, (change + 360) % 360);
    viewRotation = (viewRotation + change + 360) % 360;
    describeRotation();
    resize(scaleMode==='page' ? { page:anchor.page, offset:0, inline:.5 }
      : { ...anchor, inline: updated.x, offset: updated.y });
  }
  function resize(anchor = readingAnchor(), remainingPasses = 2): void {
    measuredWidth = viewport.clientWidth;
    measuredHeight = viewport.clientHeight;
    if (!measuredWidth || !measuredHeight) {
      current = clampPage(anchor.page);
      viewedOffset = anchor.offset;
      viewedInline = anchor.inline;
      return;
    }
    const width = Math.max(32, measuredWidth - 24 - (paired() ? spreadGap : 0));
    const height = Math.max(64, measuredHeight - 24);
    for (const row of rows) {
      const sizes = row.members.map(paperSize);
      const rowWidth = sizes.reduce((sum, paper) => sum + paper.width, row.spacer ? itemAt(sizes, 0).width : 0);
      const rowHeight = Math.max(...sizes.map(paper => paper.height));
      const scale = typeof scaleMode === 'number' ? pixelsPerPoint * percent(scaleMode) / 100
        : scaleMode === 'page' ? Math.min(width / rowWidth, height / rowHeight) : width / rowWidth;
      for (const [index, page] of row.members.entries()) {
        const paper = itemAt(sizes, index);
        page.scale = scale;
        page.stage.style.inlineSize = paper.width * scale + 'px';
        page.stage.style.aspectRatio = paper.width + ' / ' + paper.height;
        page.surface.style.inlineSize = page.width * scale + 'px';
        page.surface.style.blockSize = page.height * scale + 'px';
        page.surface.style.transform = 'translate(-50%, -50%) rotate(' + viewRotation + 'deg)';
      }
      if (row.spacer) row.spacer.style.inlineSize = itemAt(sizes, 0).width * scale + 'px';
    }
    // Changing from a fixed zoom to Fit can remove one scrollbar and then
    // the other. A whole back/forward trip may run before ResizeObserver,
    // with no net change in its observed size. Settle the fit before jump().
    if (typeof scaleMode !== 'number' && remainingPasses > 0
        && (measuredWidth !== viewport.clientWidth || measuredHeight !== viewport.clientHeight)) {
      resize(anchor, remainingPasses - 1);
      return;
    }
    const origin = viewport.getBoundingClientRect().top - viewport.scrollTop;
    for (const row of rows) {
      row.top = row.node.getBoundingClientRect().top - origin;
      for (const page of row.members) page.top = row.top;
    }
    jump(anchor.page, anchor.offset, anchor.inline);
    pump();
    commentPopups.refresh();
  }
  function zoom(mode: Scale): void {
    const focus = typeof mode === 'number' ? inputAnchor ?? visibleTextAnchor() : undefined;
    if (focus && typeof mode === 'number' && focus.slot.stage.isConnected && !focus.slot.stage.hidden) {
      const currentPercent = focus.slot.scale / pixelsPerPoint * 100;
      if (currentPercent > 0 && Math.abs(currentPercent - percent(mode)) >= .001) {
        zoomAtPoint(focus.slot,focus.x,focus.y,mode/currentPercent);
        return;
      }
    }
    const anchor = readingAnchor();
    scaleMode = typeof mode === 'number' ? percent(mode) : mode;
    // Fitting a full page must also reveal the part above the old anchor.
    resize(mode==='page' ? {page:anchor.page,offset:0,inline:.5} : anchor);
  }

  function zoomAtPoint(slot:Page,clientX:number,clientY:number,factor:number) {
    if (factor===1 || slot.stage.hidden || signal.aborted) return;
    const before=slot.stage.getBoundingClientRect();
    if (!before.width || !before.height) return;
    const x=(clientX-before.left)/before.width,y=(clientY-before.top)/before.height;
    const next=percent(slot.scale/pixelsPerPoint*100*factor);
    if (Math.abs(next-slot.scale/pixelsPerPoint*100)<.001) return;
    scaleMode=next;
    resize({...readingAnchor(),page:slot.number});
    const after=slot.stage.getBoundingClientRect();
    viewport.scrollLeft+=after.left+after.width*x-clientX;
    viewport.scrollTop+=after.top+after.height*y-clientY;
    appliedScroll={left:viewport.scrollLeft,top:viewport.scrollTop};
    const settled=slot.stage.getBoundingClientRect(), view=viewport.getBoundingClientRect();
    const offset=clampOffset((view.top-settled.top)/settled.height);
    const inline=clampOffset((view.left+viewport.clientWidth/2-settled.left)/settled.width);
    remember(offset,inline);
    refreshTiles();
  }
  bindPdfTouch({
    viewport,signal,textPoint,word:readingWord,
    enabled:()=>mounted && !presenting && !inlineText?.hasEdit() && !freeText?.owns(),
    canSelect:()=>!options.editing && !viewport.hasAttribute('data-pdf-pan') && object(snapshot.pdfAccess).copy!==false,
    zoom:(stage,center,factor)=>{
      const slot=slots[Number(stage.dataset.page)-1];
      if (slot?.stage===stage) zoomAtPoint(slot,center.x,center.y,factor);
    },
  });
  let wheelFrame:number|undefined;
  let wheelDelta=0;
  viewport.addEventListener('wheel', event=>{
    if (!mounted || presenting) return;
    if (!event.ctrlKey && !event.metaKey) {
      if (event.shiftKey && event.deltaX===0 && event.deltaY && viewport.scrollWidth>viewport.clientWidth) {
        event.preventDefault();
        const unit=event.deltaMode===WheelEvent.DOM_DELTA_LINE ? 16
          : event.deltaMode===WheelEvent.DOM_DELTA_PAGE ? viewport.clientWidth : 1;
        viewport.scrollBy({left:event.deltaY*unit,behavior:'instant'});
      }
      return;
    }
    const stage=event.target instanceof Element ? event.target.closest<HTMLElement>('.pdf-stage') : undefined;
    const slot=slots[Number(stage?.dataset.page)-1];
    if (!slot || slot.stage!==stage) return;
    event.preventDefault();
    if (inlineText?.hasEdit() || freeText?.owns() || viewport.matches('[data-pdf-drawing],[data-pdf-cropping],[data-pdf-panning],[data-pdf-object-drag]')) return;
    const unit=event.deltaMode===WheelEvent.DOM_DELTA_LINE ? 16 : event.deltaMode===WheelEvent.DOM_DELTA_PAGE ? viewport.clientHeight : 1;
    wheelDelta+=event.deltaY*unit;
    if (wheelFrame!==undefined) return;
    const { clientX,clientY }=event;
    wheelFrame=requestAnimationFrame(()=>{
      wheelFrame=undefined;
      const delta=wheelDelta;
      wheelDelta=0;
      zoomAtPoint(slot,clientX,clientY,Math.exp(-delta*.002));
    });
  },{passive:false,signal});
  signal.addEventListener('abort',()=>{ if (wheelFrame!==undefined) cancelAnimationFrame(wheelFrame) },{once:true});

  function canScroll(): boolean { return scrolling && mounted && !presenting && !paged() && !document.hidden && !signal.aborted }
  function syncPlayback(): void {
    autoScroll.hidden = scrollRate.hidden = paged();
    autoScroll.setAttribute('aria-pressed', String(scrolling));
    if (canScroll()) {
      if (!scrollFrame) {
        scrollTime = performance.now();
        scrollRemainder = 0;
        scrollFrame = requestAnimationFrame(scroll);
      }
    } else {
      cancelAnimationFrame(scrollFrame);
      scrollFrame = 0;
    }
  }
  // Returning from fullscreen can suspend animation frames even while the
  // viewport is visible. Integrate visible time up to a pause or speed change.
  // syncPlayback resets the clock after hidden intervals.
  function advanceScroll(): void {
    const now = performance.now();
    scrollRemainder += scrollSpeed * Math.min(500, now - scrollTime) / 1000;
    scrollTime = now;
    const movement = Math.floor(scrollRemainder);
    scrollRemainder -= movement;
    if (movement) viewport.scrollTop += movement;
  }
  function scroll(): void {
    scrollFrame = 0;
    if (!canScroll()) return;
    advanceScroll();
    if (viewport.scrollTop >= viewport.scrollHeight - viewport.clientHeight - 1) {
      scrolling = false;
      scrollOrigin = undefined;
      syncPlayback();
    } else scrollFrame = requestAnimationFrame(scroll);
  }
  function present(): void {
    if (presenting) return;
    const anchor = location();
    presenting = true;
    syncPlayback();
    const layerConfig = object(object(snapshot.optionalContent).defaultConfig);
    const radioGroups: string[][] = isList(layerConfig.radioButtonGroups)
      ? layerConfig.radioButtonGroups.filter(isList).map(group => group.filter(id => typeof id === 'string')) : [];
    const layers = Object.fromEntries(Object.entries(object(snapshot.layerVisibility))
      .filter((entry): entry is [string, boolean] => typeof entry[1] === 'boolean'));
    startPdfPresentation(app, { page: current, count: slots.length, signal,
      settings: page => object(slots[page - 1]?.info.presentation),
      layers, radioGroups,
      read: async (page, cancellation, overrides) => {
        const slot = itemAt(slots, page - 1);
        const scale = Math.min(4096 / Math.max(slot.width, slot.height),
          window.devicePixelRatio * Math.min(window.innerWidth / slot.width, window.innerHeight / slot.height));
        return (await raster(slot, scale, cancellation, false, false, overrides)).canvas;
      },
      closed: () => {
        requestAnimationFrame(() => {
          if (signal.aborted) return;
          scaleMode = anchor.scale;
          resize(anchor);
          presenting = false;
          presentationControl.focus({ preventScroll: true });
          syncPlayback();
        });
      },
    });
  }

  function outlines(items: PdfBookmark[]): MenuAction[] {
    return items.map(item => {
      const children = outlines(item.items);
      const run = () => follow(item);
      return {
        label: item.title || local(['书签', 'Bookmark']),
        disabled: !(value(item.pageNumber)>0 && value(item.pageNumber)<=slots.length) && !children.length,
        ...(item.pageNumber===current ? {icon:'check'} : {}),
        run,
        ...(children.length ? { children: item.pageNumber ? [
          { label: local(['跳到此书签', 'Go to this bookmark']), run }, ...children,
        ] : children } : {}),
      };
    });
  }
  function readingAnchor(): Anchor { return { page: current, offset: viewedOffset, inline: viewedInline } }
  function location(): PdfViewLocation { return { ...readingAnchor(), scale: scaleMode, rotation: viewRotation, mode, cover } }
  function pushHistory(prior:PdfViewLocation): void {
    history.push(prior);
    if (history.length>100) history.shift();
    forward.length=0;
  }
  function jumpWithHistory(page:number): void {
    if (!slots[page-1]) return;
    if (page!==current) pushHistory(location());
    jump(page);
  }
  function restoreLocation(from: PdfViewLocation[], to: PdfViewLocation[]): void {
    const target = from.pop();
    if (!target) return;
    to.push(location());
    scaleMode = target.scale;
    viewRotation=target.rotation;
    describeRotation();
    if (mode!==target.mode || cover!==target.cover) {
      mode=target.mode;
      cover=target.cover;
      localStorage.setItem(modeKey,mode);
      localStorage.setItem(coverKey,String(cover));
      arrangePages();
    }
    resize(target);
  }
  function follow(target: ReturnType<typeof pdfViewTarget>, rememberLocation = true): void {
    const page = slots[value(target.pageNumber) - 1];
    if (!page) return;
    const prior = location();
    if (rememberLocation) pushHistory(prior);
    const args = target.parameters ?? [];
    const fit = target.fit;
    let offset = 0;
    let horizontal: number | undefined;
    const [left, , , top] = pageBox(page);
    if (fit === 'Fit' || fit === 'FitB') scaleMode = 'page';
    if (fit === 'FitH' || fit === 'FitBH') {
      scaleMode = 'width';
      if (typeof args[0] === 'number') offset = screenPoint(page, left, args[0]).y;
    }
    if (fit === 'FitV' || fit === 'FitBV') {
      scaleMode = percent((viewport.clientHeight - 24) / paperSize(page).height / pixelsPerPoint * 100);
      if (typeof args[0] === 'number') horizontal = screenPoint(page, args[0], top).x;
    }
    if (fit === 'XYZ') {
      if (typeof args[2] === 'number' && args[2] > 0) scaleMode = percent(args[2] * 100);
      const position = screenPoint(page, typeof args[0] === 'number' ? args[0] : left, typeof args[1] === 'number' ? args[1] : top);
      offset = args[1] == null && prior.page === page.number ? prior.offset : position.y;
      if (args[0] != null) horizontal = position.x;
    }
    if (fit === 'FitR' && isBox(args)) {
      const first = screenPoint(page, args[0], args[1]);
      const last = screenPoint(page, args[2], args[3]);
      const size = paperSize(page);
      const width = Math.max(1, Math.abs(last.x - first.x) * size.width);
      const height = Math.max(1, Math.abs(last.y - first.y) * size.height);
      scaleMode = percent(Math.min((viewport.clientWidth - 24) / width, (viewport.clientHeight - 24) / height) / pixelsPerPoint * 100);
      offset = Math.min(first.y, last.y);
      horizontal = Math.min(first.x, last.x);
    }
    resize({ page: page.number, offset: clampOffset(offset), inline: fit === 'XYZ' && prior.page === page.number ? prior.inline : .5 });
    if (horizontal !== undefined) {
      const paper = page.stage.getBoundingClientRect();
      viewport.scrollLeft += paper.left + horizontal * paper.width - viewport.getBoundingClientRect().left;
      moved();
    }
  }

  async function raster(slot: Page, scale: number, cancellation: AbortSignal, retain = true, print = false, layers?: Record<string, boolean>,
    printComments?: boolean, ratio = retain ? window.devicePixelRatio : 1, printForms?:boolean, printBox?:string) {
    const data = print || layers ? await options.read(slot.number, cancellation, print, layers, printComments, printForms, undefined, printBox)
      : slot.snapshot ?? await options.read(slot.number,cancellation,undefined,undefined,undefined,undefined,undefined,undefined,!retain);
    cancellation.throwIfAborted();
    const painted=await paintPdfPageProjection(app,data,scale,ratio,
      name=>options.asset(name,cancellation),cancellation);
    cancellation.throwIfAborted();
    if(retain)slot.snapshot=data;
    return painted;
  }
  const textTargets = new WeakMap<HTMLElement, Fields>();
  const verticalText = new WeakMap<HTMLElement, VerticalGlyph[]>();
  const retainedSelectionName = 'mokrew-pdf-retained-selection';
  let heldNativeSelection: Range | undefined;
  function nativeTextPoints(slot: Page, selection: PdfSelection | undefined) {
    if (!editingText() || selection?.page !== slot.number || !selection.nativeTextRange) return;
    const runs = slot.surface.querySelectorAll<HTMLElement>('[data-office-pdf-text]');
    const find = ({item: saved,offset}: { item: Fields; offset: number }) => {
      const target = object(saved.editTarget);
      for (const span of runs) {
        const item = textTargets.get(span);
        const node = span.firstChild;
        if (item?.text !== saved.text || item?.x !== saved.x || item?.y !== saved.y
          || !(node instanceof Text) || offset < 0 || offset > node.length) continue;
        const address = object(item?.editTarget);
        if (typeof target.nodeId === 'string' || typeof address.nodeId === 'string') {
          if (samePdfEditorNode(target, address)) return {node,offset};
        } else if (['streamObjectNumber','streamGenerationNumber','operatorIndex','textOperandIndex']
          .every(field => address[field] === target[field])) return {node,offset};
      }
      return undefined;
    };
    const anchor = find(selection.nativeTextRange.anchor), focus = find(selection.nativeTextRange.focus);
    if (anchor && focus) return {anchor,focus};
    return undefined;
  }
  function clearHeldNativeSelection(): void {
    if (!heldNativeSelection) return;
    CSS.highlights.get(retainedSelectionName)?.delete(heldNativeSelection);
    heldNativeSelection = undefined;
    viewport.removeAttribute('data-pdf-selection-held');
  }
  function restoreNativeTextSelection(focusViewport = false, slot = slots[current - 1]): void {
    if (!slot || heldNativeSelection || signal.aborted || !viewport.isConnected) return;
    const points = nativeTextPoints(slot, options.objectSelection?.());
    if (!points) return;
    if (focusViewport) viewport.focus({preventScroll:true});
    const {anchor,focus} = points;
    window.getSelection()?.setBaseAndExtent(anchor.node,anchor.offset,focus.node,focus.offset);
  }
  function holdNativeTextSelection(): (() => void) | undefined {
    const slot = slots[current - 1];
    const points = slot && nativeTextPoints(slot,options.objectSelection?.());
    if (!points) return;
    const {anchor,focus} = points;
    const range = document.createRange();
    const reversed = anchor.node === focus.node ? anchor.offset > focus.offset
      : Boolean(anchor.node.compareDocumentPosition(focus.node) & Node.DOCUMENT_POSITION_PRECEDING);
    const start = reversed ? focus : anchor, end = reversed ? anchor : focus;
    range.setStart(start.node,start.offset);
    range.setEnd(end.node,end.offset);
    clearHeldNativeSelection();
    heldNativeSelection = range;
    let highlight = CSS.highlights.get(retainedSelectionName);
    if (!highlight) CSS.highlights.set(retainedSelectionName,highlight = new Highlight());
    highlight.add(range);
    viewport.setAttribute('data-pdf-selection-held','');
    return () => { if (heldNativeSelection === range) clearHeldNativeSelection() };
  }
  const glyphTargets = new WeakMap<HTMLElement, PdfGlyphHit[] | undefined>();
  const pathTargets = new WeakMap<Fields,PdfHitShape[]>();
  const objectTargets = new WeakMap<Fields,PdfObjectPick[]>();
  function graphicsPaths(content: Fields) {
    let shapes=pathTargets.get(content);
    if (!shapes) {
      const candidates=[...list(content.pathHits), ...list(content.formHits)]
        .sort((left,right)=>value(object(left.source).paintOrder)-value(object(right.source).paintOrder));
      shapes=pdfPathShapes(candidates);
      pathTargets.set(content,shapes);
    }
    return shapes;
  }
  function selectableGraphics(slot: Page, pageContent?: Fields): PdfObjectPick[] {
    if(textOnly())return [];
    const content=pageContent ?? list(slot.snapshot?.pages)[0];
    if (!content) return [];
    let records=objectTargets.get(content);
    if (!records) {
      records=pdfObjectPicks(content,graphicsPaths(content),slot.width,slot.height);
      objectTargets.set(content,records);
    }
    return records;
  }
  const glyphTester = options.editing ? document.createElement('canvas').getContext('2d') : null;
  function glyphPoint(slot: Page, point: {x:number;y:number}) {
    const paper=onPaper(slot,point.x,point.y);
    return {x:paper.x*slot.width,y:(1-paper.y)*slot.height};
  }
  function glyphAt(slot: Page, point: {x:number;y:number}) {
    if (!glyphTester) return;
    const {x,y}=glyphPoint(slot,point);
    for (const span of Array.from(slot.stage.querySelectorAll<HTMLElement>('[data-office-pdf-text]')).reverse()) {
      let glyphs=glyphTargets.get(span);
      if (!glyphTargets.has(span)) {
        glyphs=pdfGlyphHitGeometry(textTargets.get(span)?.glyphHitShapes);
        glyphTargets.set(span,glyphs);
      }
      if (glyphs && pdfGlyphAt(glyphTester,glyphs,x,y)) return span;
    }
    return undefined;
  }
  function wholeGlyphRange(item:Fields,word:string,start:number,end:number):[number,number] {
    if (start>=end || start===0 && end===word.length) return [start,end];
    const graphemes=readingGraphemeSegmenter.segment(word);
    const within=isList(item.compoundGlyphRanges) ? item.compoundGlyphRanges.filter(isPair) : [];
    const bounds=new Set<number>([word.length]);
    let index=0;
    for(const cluster of graphemes) {
      let span=within[index];
      while(span && span[1]<=cluster.index)span=within[++index];
      if (!span || cluster.index<=span[0]) bounds.add(cluster.index);
    }
    while(start>0 && !bounds.has(start)) start--;
    while(end<word.length && !bounds.has(end)) end++;
    return [start,end];
  }
  function selectedPdfText(range:Range): string {
    const pieces: {text:string;line:string;spaceBefore:boolean;group?:string;index?:number;gap?:string}[]=[];
    for (const span of viewport.querySelectorAll<HTMLElement>('.pdf-text span')) {
      if (!range.intersectsNode(span)) continue;
      const item=textTargets.get(span);
      const word=span.textContent ?? '';
      if (!item || !word) continue;
      const node=span.firstChild;
      const start=range.startContainer===node ? range.startOffset : 0;
      const end=range.endContainer===node ? range.endOffset : word.length;
      if (start>=end) continue;
      const page=span.closest<HTMLElement>('.pdf-stage')?.dataset.page;
      const line=page+':'+String(item.readingLine ?? item.y);
      const gap=object(item.layoutBreak);
      pieces.push({...(typeof gap.group==='string' && typeof gap.before==='string' ? {
        group:page+':'+gap.group,index:value(gap.index),gap:gap.before,
      }:{}),text:typeof item.actualText==='string' && !item.shaped ? item.actualText : word.slice(...wholeGlyphRange(item,word,start,end)),line,spaceBefore:item.spaceBefore===true});
    }
    return pieces.map((piece,index)=>{
      const prior=pieces[index-1];
      const continuous=prior && piece.group!==undefined && prior.group===piece.group && prior.index!==undefined && prior.index+1===piece.index;
      const separator=!prior?'':continuous?piece.gap:piece.line!==prior.line?'\n':piece.spaceBefore?' ':'';
      return (separator??'')+piece.text;
    }).join('');
  }
  window.document.addEventListener('copy', event => {
    const selection=window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !event.clipboardData) return;
    const range=selection.getRangeAt(0);
    if (!viewport.contains(range.startContainer) || !viewport.contains(range.endContainer)) return;
    const selected=selectedPdfText(range);
    if (!selected) return;
    event.preventDefault();
    if (object(snapshot.pdfAccess).copy===false) return;
    event.clipboardData.setData('text/plain',selected);
  },{signal});
  async function draw(slot: Page, scale: number, ratio: number, cancellation: AbortSignal): Promise<void> {
    const fresh = !slot.snapshot;
    const overviewScale=pdfRasterPreviewScale(slot,scale,ratio);
    const { page, canvas, prepared, renderResources } = await raster(slot, overviewScale, cancellation, true, false, undefined, undefined, ratio);
    cancellation.throwIfAborted();
    if (scale!==rasterScale(slot) || ratio!==window.devicePixelRatio) return;
    if (options.editing) {
      slot.imagePreviews = new Map(list(prepared.images).flatMap(image => {
        const key = pdfObjectKey('image',image);
        const url = stringValue(image.imageUrl);
        return key && url.startsWith('data:image/') ? [[key,url] as const] : [];
      }));
    }
    slot.tiles?.dispose();
    setOptionalField(slot, 'tiles', overviewScale<scale ? mountPdfRasterTiles(slot.stage,viewport,prepared,renderResources,scale,ratio) : undefined);
    function attachTiles() {
      if (!slot.tiles) return;
      canvas.after(slot.tiles.layer);
      slot.tiles.refresh(viewRotation);
    }
    if (slot.number===current) options.readingQuality?.(pdfInferredReadingQuality(page));
    const painted = slot.stage.querySelector('canvas.pdf-page');
    slot.surface.dataset.pdfRevision = String(object(slot.snapshot?.astRevision).revision ?? '');
    if (!fresh && slot.stage.querySelector('.pdf-text')) {
      if (painted) painted.replaceWith(canvas);
      else slot.surface.prepend(canvas);
      attachTiles();
      if (!commentPopups.has(slot.stage)) mountComments(slot,list(page.annotations));
      return;
    }
    options.ready?.(slot.number,page);
    const layer = element('div', 'pdf-text');
    const selection = options.objectSelection?.();
    const measure = canvas.getContext('2d');
    const imagePage = list(page.images).some(image => image.inPageResources !== false);
    const runs: { span: HTMLElement; size: number; width: number; angle: number; axes?:number[] }[] = [];
    slot.stage.removeAttribute('data-pdf-vertical-page');
    let hasTextEntry = false;
    for (const [index,item] of list(page.textItems).entries()) {
      if (typeof item.text !== 'string' || !item.text) continue;
      const span = element('span', '', item.text);
      span.dataset.pdfSearchRun=String(index);
      if(item.shaped)span.dir='auto';
      if (item.source === 'ocr') span.dataset.pdfTextSource = 'ocr';
      if (typeof object(item.ocrBlock).ref === 'string') span.dataset.pdfOcrBlock = String(object(item.ocrBlock).ref);
      const { requestedName, substituteName } = object(item.fontSubstitution);
      if (typeof requestedName === 'string' && typeof substituteName === 'string') {
        span.title = local(['字体替代', 'Font substitution']) + ' · ' + requestedName + ' → ' + substituteName;
        span.dataset.pdfFontSubstitute = substituteName;
      }
      textTargets.set(span, item);
      const vertical = item.writingMode===1 && (!options.editing || editablePdfInlineRun(item)) && hasVerticalGlyphs(item.verticalGlyphs)
        ? item.verticalGlyphs : undefined;
      if (options.editing && imagePage && (item.glyphOutlineStatus === 'not-painted' || item.paintsVisibleInk === false)) {
        span.dataset.pdfNonpaintingText = '';
      } else if (options.editing) {
        span.dataset.officePdfText = '';
        const target = selection?.page === slot.number ? selection.text : undefined;
        if (target?.text === item.text && target.x === item.x && target.y === item.y) span.classList.add('office-active-object');
        if (inlineText && editablePdfInlineRun(item)) {
          span.dataset.pdfInlineTextTarget = '';
          span.tabIndex = hasTextEntry ? -1 : 0;
          span.setAttribute('aria-keyshortcuts', 'Enter F2');
          hasTextEntry = true;
        }
        const editNotice=pdfNativeEditNotice(item);
        if (editNotice) {
          const reason=local(editNotice);
          span.dataset.pdfTextEditRestricted='';
          span.title=[span.title,reason].filter(Boolean).join(' · ');
          span.setAttribute('aria-description',reason);
        }
      }
      const size = Math.max(1, value(item.height));
      if (vertical?.length) {
        let left=Infinity,right=-Infinity,bottom=Infinity,top=-Infinity;
        for (const {points} of vertical) for (let i=0;i<points.length;i+=2) {
          left=Math.min(left,itemAt(points, i));
          right=Math.max(right,itemAt(points, i));
          bottom=Math.min(bottom,itemAt(points, i+1));
          top=Math.max(top,itemAt(points, i+1));
        }
        slot.stage.setAttribute('data-pdf-vertical-page','');
        span.dataset.pdfVerticalText='';
        span.style.left=left/slot.width*100+'%';
        span.style.top=(slot.height-top)/slot.height*100+'%';
        span.style.width=(right-left)/slot.width*100+'%';
        span.style.height=(top-bottom)/slot.height*100+'%';
        span.style.fontSize=Math.max(1,(top-bottom)/[...item.text].length)/slot.width*100+'cqw';
        verticalText.set(span,vertical);
        layer.append(span);
        continue;
      }
      span.style.left = value(item.x) / slot.width * 100 + '%';
      span.style.top = (slot.height - value(item.y) - size) / slot.height * 100 + '%';
      span.style.fontSize = size / slot.width * 100 + 'cqw';
      const transform = isList(item.transform) ? item.transform : [];
      const [a,b,c,d]=[value(transform[0]),value(transform[1]),value(transform[2]),value(transform[3])];
      const sx=Math.hypot(a,b),sy=Math.hypot(c,d);
      const axes=sx && sy && (a*d-b*c<0 || Math.abs(a*c+b*d)>sx*sy*1e-7) ?
        [a/sx,-b/sx,-c/sy,d/sy] : undefined;
      runs.push({ span, size, width: value(item.width), angle: -Math.atan2(b,a),...(axes !== undefined && { axes }) });
      layer.append(span);
    }
    slot.surface.replaceChildren(canvas, layer);
    attachTiles();
    if(waitingForText?.page===slot.number) queueMicrotask(()=>resumeText(slot));
    const annotations = list(page.annotations);
    for (const annotation of annotations) {
      if (annotation.subtype === 'Redact') mountRedactionMark(slot, annotation);
      if (options.editing) {
        const rect=annotation.rect;
        if (annotation.subtype==='Link' && annotation.screenVisible!==false && isBox(rect)) {
          const outline=element('div','pdf-link-target-outline');
          outline.setAttribute('aria-hidden','true');
          placeOnPaper(outline,slot,rect);
          slot.surface.append(outline);
        }
      }
    }
    paintAnnotationBatch(slot,annotations);
    mountComments(slot,annotations);
    const widths = runs.map(({ span, size }) => {
      const laidOut = span.offsetWidth / slot.scale;
      if (laidOut > 0 || !measure) return laidOut;
      measure.font = size + 'px sans-serif';
      return measure.measureText(span.textContent ?? '').width;
    });
    for (const [index, { span, width, angle, axes }] of runs.entries()) {
      const laidOut = itemAt(widths, index);
      if (laidOut > 0 && width > 0) {
        const basis=axes ? 'matrix('+axes.join(',')+',0,0)' : 'rotate(' + angle + 'rad)';
        span.style.transform = basis+' scaleX(' + width / laidOut + ')';
      }
    }
    if (searchPages.has(slot.number)) paintPageSearch(slot);
    if (selection?.page === slot.number && selection.text && !selection.selectedText) highlightTextBlock(slot,selection.text,selection.textBlocks);
    if (options.fillField || options.openSignatures) mountPageWidgets(slot, page);
    if (options.resetFieldAction) {
      const visible = new Set(list(page.annotations).map(item => item.id));
      for (const field of list(slot.snapshot?.formFields ?? snapshot.formFields)) {
        if (field.type !== 'Btn' || !(value(field.flags) & (1 << 16)) || (value(field.flags) & 1) || !stringValue(field.name)) continue;
        for (const widget of list(field.widgets)) {
          const rect = widget.rect;
          if (widget.pageNumber !== slot.number || !visible.has(widget.id)
            || !isList(rect) || rect.length !== 4 || !rect.every(entry => typeof entry === 'number')) continue;
          const action=object(widget.action);
          const reset=action.type==='ResetForm' && writableForm;
          const url=action.type==='URI' ? safePdfLink(action.uri,action.baseUri) : undefined;
          if (!reset && !url) continue;
          const caption = stringValue(object(widget.appearanceCharacteristics).normalCaption ?? field.alternateName ?? field.name);
          const buttonLabel = local(reset ? ['重置表单 · ', 'Reset form · '] : ['打开链接 · ','Open link · ']) + caption;
          const control = button(buttonLabel, event => {
            if (url && event.currentTarget instanceof HTMLElement) confirmExternalLink(event.currentTarget,url);
            else options.resetFieldAction?.(stringValue(field.name), stringValue(widget.id));
          }, undefined, 'pdf-internal-link');
          control.textContent = '';
          control.dataset.pdfFormAction = stringValue(widget.id);
          placeOnPaper(control, slot, rect);
          slot.surface.append(control);
        }
      }
    }
    if (!options.editing) for (const item of list(page.annotations)) {
      if (item.subtype==='3D') mountClassicModel(slot,item);
      const target = pdfViewTarget(item.destination);
      const box = item.rect;
      const action = object(item.action);
      const url = action.type === 'URI' ? safePdfLink(action.uri, action.baseUri) : undefined;
      const embedded=options.openEmbeddedLink && action.type==='GoToE' && !action.file && list(action.targets).length>0;
      if (item.subtype !== 'Link' || !isList(box) || box.length !== 4
        || !box.every(entry => typeof entry === 'number') || value(item.flags) & (2 | 32)) continue;
      const description=stringValue(item.contents).trim().slice(0,160);
      const internal=Boolean(slots[value(target.pageNumber)-1]);
      const label = internal ? local(['跳到 PDF 第 ', 'Go to PDF page ']) + target.pageNumber
        : embedded ? local(['打开内嵌 PDF 页面','Open embedded PDF page'])+(description ? ' · '+description : '')
          : url ? local(['打开链接 · ', 'Open link · '])+url.href : local(['链接不可用','Link unavailable'])+(description ? ' · '+description : '');
      const link = button(label, event => {
        if (internal) follow(target);
        else if (url && event.currentTarget instanceof HTMLElement) confirmExternalLink(event.currentTarget,url);
        else if (embedded) options.openEmbeddedLink?.(slot.number,stringValue(item.id));
        else app.alert(local(['此 PDF 链接的目标或动作不可用。','The destination or action for this PDF link is unavailable.']));
      }, undefined, 'pdf-internal-link');
      link.textContent = '';
      link.setAttribute('role', 'link');
      link.dataset.pdfLink = stringValue(item.id);
      if (!internal && !url && !embedded) link.dataset.pdfLinkUnavailable='';
      placeOnPaper(link, slot, box);
      slot.surface.append(link);
    }
    const selected = options.annotationSelection?.();
    if (selected?.pageNumber === slot.number && annotationForTool(activeTool(),selected.subtype)) highlightAnnotation(slot, selected);
    if (selection?.page===slot.number) paintSelectedFieldWidgets(slot,selection.fieldWidgets);
    if (selection?.page===slot.number && editingText()) {
      if (selection.image) highlightImage(slot,selection.image);
      if (selection.objects?.length) paintGraphicSelection(slot,selection.objects);
      restoreNativeTextSelection(false,slot);
      const offset=options.takeHistoryCaret?.(slot.number);
      if (offset!==undefined && selection.text && !selection.nativeTextRange && !signal.aborted && viewport.isConnected) {
        const point={item:selection.text,offset};
        const fresh=nativeTextPoints(slot,{...selection,nativeTextRange:{anchor:point,focus:point}});
        const span=fresh?.focus.node.parentElement;
        if (fresh && span?.hasAttribute('data-pdf-inline-text-target')) {
          span.focus({preventScroll:true});
          if (document.activeElement===span) window.getSelection()?.collapse(fresh.focus.node,offset);
        }
      }
    }
    if (canHighlight) {
      for (const item of list(page.annotations)) {
        const linked = indexedWidgets.get(stringValue(item.id));
        if (!linked?.field.terminal || value(linked.field.flags) & 1 || value(item.flags) & (2 | 32)
          || !isBox(item.rect)) continue;
        const mark = element('div', 'pdf-form-field-highlight');
        mark.dataset.pdfFormHighlight = stringValue(item.id);
        mark.setAttribute('aria-hidden', 'true');
        placeOnPaper(mark, slot, item.rect);
        slot.surface.append(mark);
      }
    }
    if (ocrRegion?.page === slot.number) paintOcrRegion(slot, ocrRegion.bounds);
    if (slot.number===current) updateObjectClipOutline();
  }
  function placeOnPaper(node: HTMLElement, slot: Page, box: number[]): void {
    const a = onPaper(slot, itemAt(box, 0), itemAt(box, 1));
    const b = onPaper(slot, itemAt(box, 2), itemAt(box, 3));
    node.style.left = Math.min(a.x, b.x) * 100 + '%';
    node.style.top = Math.min(a.y, b.y) * 100 + '%';
    node.style.width = Math.abs(a.x - b.x) * 100 + '%';
    node.style.height = Math.abs(a.y - b.y) * 100 + '%';
  }
  function mountComments(slot:Page,annotations:Fields[]):void {
    commentPopups.mount({stage:slot.stage,surface:slot.surface,screen:(x,y)=>screenPoint(slot,x,y),
      place:(node,box)=>placeOnPaper(node,slot,box)},annotations);
  }
  function mountRedactionMark(slot: Page, annotation: Fields): void {
    if (annotation.screenVisible === false || value(annotation.flags) & (2 | 32)) return;
    const box = annotation.rect;
    if (!isBox(box)) return;
    const namespace = 'http://www.w3.org/2000/svg';
    const layer = document.createElementNS(namespace, 'svg');
    layer.classList.add('pdf-redaction-mark');
    if (!options.editing) layer.dataset.reading = 'true';
    layer.dataset.markId = stringValue(annotation.id);
    layer.setAttribute('aria-hidden', 'true');
    layer.setAttribute('viewBox', '0 0 1000 1000');
    layer.setAttribute('preserveAspectRatio', 'none');
    const title = document.createElementNS(namespace, 'title');
    title.textContent = local(['待遮盖', 'Marked for redaction']);
    layer.append(title);
    const rect = [box[0], box[3], box[2], box[3], box[0], box[1], box[2], box[1]];
    const quads = annotation.quadPoints;
    const polygons = numbers(quads) && quads.length >= 8 && quads.length % 8 === 0
      ? quads : rect;
    for (let i = 0; i < polygons.length; i += 8) {
      const coords=polygons.slice(i,i+8);
      if(!isQuad(coords))continue;
      const polygon = document.createElementNS(namespace, 'polygon');
      const outline=[onPaper(slot,coords[0],coords[1]),onPaper(slot,coords[2],coords[3]),
        onPaper(slot,coords[6],coords[7]),onPaper(slot,coords[4],coords[5])];
      polygon.setAttribute('points', outline.map(point => {
        return `${point.x * 1000},${point.y * 1000}`;
      }).join(' '));
      layer.append(polygon);
    }
    slot.surface.append(layer);
  }
  function focusWidget(slot: Page, id: string): boolean {
    const field = [...slot.surface.querySelectorAll<HTMLElement>('.pdf-page-widget')]
      .find(element => element.dataset.pdfWidget === id);
    const control = field?.querySelector<HTMLElement>('input, textarea, select, button');
    control?.focus({ preventScroll: true });
    return Boolean(control);
  }
  function focusFormWidget(id: string, page?:number): void {
    const linked=indexedWidgets.get(id);
    const slot=slots[value(linked?.widget.pageNumber)-1];
    if (signal.aborted || activeTool()!=='fill' || !slot || page!==undefined && page!==slot.number) return;
    const bounds=linked?.widget.rect;
    const top=isBox(bounds) ? screenPoint(slot,bounds[0],bounds[3]).y : 0;
    options.formFocus?.set(id);
    if (slot.number!==current) jump(slot.number,Math.max(0,top-.12));
    focusWidget(slot,id);
  }
  function mountPageWidgets(slot: Page, page: Fields): void {
    const set = writableForm ? options.fillField : undefined;
    const annotations = list(page.annotations).filter(item => item.subtype === 'Widget'
      && item.screenVisible !== false && !(value(item.flags) & (2 | 32)))
      .sort((left, right) => widgetPosition(stringValue(left.id)) - widgetPosition(stringValue(right.id)));
    for (const widget of annotations) {
      const id = stringValue(widget.id);
      const field = indexedWidgets.get(id)?.field;
      if (!field || !isBox(widget.rect)) continue;
      if (field.type === 'Sig' && options.openSignatures) {
        const signed=field.signatureStatus==='signed' || object(field.signatureLock).signed===true;
        const restricted=!signed && (field.signatureStatus==='restricted' || !writableForm);
        if (!options.editing && !signed && !restricted) continue;
        const state=local(signed ? ['已签署','Signed'] : restricted ? ['受限','Restricted'] : ['未签署','Unsigned']);
        const label = local(['签名域', 'Signature field']) + ' · ' + stringValue(field.alternateName ?? field.name)+' · '+state;
        const frame = element('div', 'pdf-page-widget');
        if (!options.editing) frame.dataset.pdfReadingSignature='';
        const trigger = button(label, options.openSignatures, undefined, 'pdf-page-signature-field');
        // The canvas paints the field. Invisible wrapping text would extend
        // this button's hit area across adjacent widgets at small scales.
        trigger.textContent='';
        trigger.title=label;
        const bubble=element('span','pdf-page-signature-state',state);
        bubble.setAttribute('aria-hidden','true');
        frame.append(trigger,bubble);
        placeOnPaper(frame, slot, widget.rect);
        slot.surface.append(frame);
        continue;
      }
      const allowed=object(snapshot.pdfCertifiedFill).fields;
      if (!set || isList(allowed) && !allowed.includes(field.name)) continue;
      const entry = pdfPageFormWidget(app, field, widget, set);
      if (!entry) continue;
      const { control, frame } = entry;
      placeOnPaper(frame, slot, widget.rect);
      control.addEventListener('focus', () => {
        focusedWidget = entry;
        options.formFocus?.set(id);
        refreshContext();
      }, { signal });
      control.addEventListener('keydown', event => {
        if (!(event instanceof KeyboardEvent) || event.isComposing || event.key !== 'Tab') return;
        const position = fieldTabOrder.findIndex(([key]) => key === id);
        const next = fieldTabOrder[position + (event.shiftKey ? -1 : 1)];
        if (!entry.validateDraft()) { event.preventDefault(); return }
        if (position < 0 || !next || !options.advanceFormFocus) return;
        event.preventDefault();
        app.act(async()=>{
          await entry.commit();
          options.advanceFormFocus?.(id,next[0]);
        });
      }, { signal });
      slot.surface.append(frame);
    }
    const focus = options.formFocus?.get();
    if (focus && activeTool() === 'fill' && slot.number === current) focusWidget(slot, focus);
  }
  function mountClassicModel(slot: Page, annotation: Fields): void {
    const id=stringValue(annotation.id);
    const details=classicModels.get(id);
    const asset=object(details?.asset);
    const ref=stringValue(asset.ref);
    const load=options.readClassicModel;
    const box=details?.displayBox ?? annotation.rect;
    if (!load || !ref || asset.modelPreview!=='static-u3d' || value(annotation.flags)&(2|32)
      || !isBox(box)) return;
    const title=local(['预览三维模型','Preview 3D model']);
    const close=local(['关闭三维模型','Close 3D model']);
    const floating=object(details?.controls).style==='Windowed';
    const control=button(title,()=>{
      if (floating) {
        options.openClassicModelWindow?.(id);
        return;
      }
      if (control.firstElementChild) {
        control.replaceChildren();
        control.setAttribute('aria-label',title);
        control.setAttribute('aria-pressed','false');
        return;
      }
      control.disabled=true;
      void load(id,ref,signal).then(result=>{
        signal.throwIfAborted();
        if (!control.isConnected) return;
        const image=element('img');
        image.dataset.pdfModelFormat='U3D';
        image.alt=stringValue(result.name) || title;
        image.src='data:image/png;base64,'+stringValue(result.image);
        control.append(image);
        control.setAttribute('aria-label',close);
        control.setAttribute('aria-pressed','true');
      }).catch(()=>{
        if (!signal.aborted) control.title=local(['此模型没有可用的几何预览。','No geometry preview is available for this model.']);
      }).finally(()=>{ control.disabled=false; });
    },undefined,'pdf-internal-link pdf-page-3d');
    control.textContent='';
    control.dataset.pdfClassic3dOnPage=id;
    if (!floating) control.setAttribute('aria-pressed','false');
    placeOnPaper(control,slot,box);
    slot.surface.append(control);
  }
  function clearOcrRegion():void {
    ocrRegion=undefined;
    viewport.querySelectorAll('.pdf-ocr-region,.pdf-ocr-overlapping-region').forEach(mark=>mark.remove());
  }
  function paintOcrRegion(slot: Page, bounds: [number, number, number, number]) {
    viewport.querySelectorAll('.pdf-ocr-region,.pdf-ocr-overlapping-region').forEach(mark=>mark.remove());
    const draw=(rect:PdfCropBox,focused:boolean)=>{
      const mark = element('div',focused ? 'pdf-ocr-region' : 'pdf-ocr-overlapping-region');
      mark.setAttribute('aria-hidden', 'true');
      if (focused && ocrRegion?.lowConfidence) mark.dataset.lowConfidence='true';
      mark.style.left = rect[0] / slot.width * 100 + '%';
      mark.style.top = (slot.height - rect[3]) / slot.height * 100 + '%';
      mark.style.width = (rect[2] - rect[0]) / slot.width * 100 + '%';
      mark.style.height = (rect[3] - rect[1]) / slot.height * 100 + '%';
      slot.surface.append(mark);
    };
    for(const rect of ocrRegion?.overlaps??[])draw(rect,false);
    draw(bounds,true);
  }
  function showOcrRegion(page: number, bounds: PdfCropBox,lowConfidence=false,overlaps?:PdfCropBox[]) {
    const slot = slots[page-1];
    if (!slot) return;
    ocrRegion = { page, bounds, lowConfidence,...(overlaps !== undefined && { overlaps }) };
    const first = turned(bounds[0] / slot.width, (slot.height - bounds[3]) / slot.height, viewRotation);
    const last = turned(bounds[2] / slot.width, (slot.height - bounds[1]) / slot.height, viewRotation);
    jump(page, Math.max(0, Math.min(first.y, last.y) - .1));
    paintOcrRegion(slot,bounds);
  }

  function pageBox(slot: Page): [number, number, number, number] {
    const box = slot.info.cropBox;
    if (isBox(box)) return box;
    return [0, 0, slot.width, slot.height];
  }
  function onPaper(slot: Page, x: number, y: number): { x: number; y: number } {
    const [left, bottom, right, top] = pageBox(slot);
    const unit = value(slot.info.userUnit) || 1;
    let inline = x - left;
    let block = top - y;
    if (slot.info.rotation === 90) { inline = y - bottom; block = x - left }
    if (slot.info.rotation === 180) { inline = right - x; block = y - bottom }
    if (slot.info.rotation === 270) { inline = top - y; block = right - x }
    return { x: inline * unit / slot.width, y: block * unit / slot.height };
  }
  function screenPoint(slot: Page, x: number, y: number): { x: number; y: number } {
    const paper = onPaper(slot, x, y);
    return turned(paper.x, paper.y, viewRotation);
  }
  function pointOnPage(slot: Page, x: number, y: number, bounds = slot.stage.getBoundingClientRect(), turn = viewRotation): { x: number; y: number } {
    const paper = turned((x - bounds.left) / Math.max(1, bounds.width), (y - bounds.top) / Math.max(1, bounds.height), (360 - turn) % 360);
    return nativePaperPoint(slot,paper.x,paper.y);
  }
  function nativePaperPoint(slot:Page, x:number, y:number): { x:number; y:number } {
    const unit = value(slot.info.userUnit) || 1;
    const left = x * slot.width / unit;
    const bottom = (1 - y) * slot.height / unit;
    const crop = pageBox(slot);
    if (slot.info.rotation === 90) return { x: crop[2] - bottom, y: crop[1] + left };
    if (slot.info.rotation === 180) return { x: crop[2] - left, y: crop[3] - bottom };
    if (slot.info.rotation === 270) return { x: crop[0] + bottom, y: crop[3] - left };
    return { x: crop[0] + left, y: crop[1] + bottom };
  }
  // Both pages share a scroll row. Clicking the other side can change the
  // reading page without ever triggering the scroll listener.
  viewport.addEventListener('pointerdown', event=>{
    if(!paired() || event.button!==0 || !(event.target instanceof Element) || presenting
      || viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing'))return;
    const stage=event.target.closest<HTMLElement>('.pdf-stage:not([hidden])');
    const slot=slots[Number(stage?.dataset.page)-1];
    if(!slot || slot.stage!==stage || slot.number===current)return;
    current=slot.number;
    if(ocrRegion && ocrRegion.page!==current)clearOcrRegion();
    const paper=stage.getBoundingClientRect();
    const view=viewport.getBoundingClientRect();
    remember(clampOffset((view.top+8-paper.top)/Math.max(1,paper.height)),viewedInline);
    controls();
  },{capture:true,signal});
  let linkPress:{control:Element;pointer:number;x:number;y:number;moved:boolean}|undefined;
  let pan: { id: number; x: number; y: number; left: number; top: number; dragging:boolean } | undefined;
  function finishPan(cancel=false):void {
    const previous=pan;
    if(!previous)return;
    pan=undefined;
    viewport.removeAttribute('data-pdf-panning');
    if(cancel){
      viewport.scrollLeft=previous.left;
      viewport.scrollTop=previous.top;
      if(linkPress?.pointer===previous.id)linkPress.moved=true;
    }
    if(viewport.hasPointerCapture(previous.id))viewport.releasePointerCapture(previous.id);
  }
  viewport.addEventListener('pointerdown', event => {
    if (pan || event.button !== 0 || !viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing')) return;
    const control=event.target instanceof Element && event.target.closest('button,input,textarea,select,a,[contenteditable]');
    if(control && (options.editing||!control.matches('button[data-pdf-link]')))return;
    // Keep an ordinary link click intact until the pointer actually pans.
    if(!control){event.preventDefault();event.stopImmediatePropagation()}
    pan = { id: event.pointerId, x: event.clientX, y: event.clientY, left: viewport.scrollLeft, top: viewport.scrollTop,dragging:false };
    viewport.setAttribute('data-pdf-panning', '');
  }, { capture: true, signal });
  window.addEventListener('pointermove', event => {
    if (pan?.id !== event.pointerId || !viewport.hasAttribute('data-pdf-pan')) return;
    if(!pan.dragging){
      if(Math.hypot(pan.x-event.clientX,pan.y-event.clientY)<4)return;
      if(linkPress?.pointer===event.pointerId)linkPress.moved=true;
      viewport.setPointerCapture(event.pointerId);
      pan.dragging=true;
    }
    event.preventDefault();
    event.stopPropagation();
    viewport.scrollLeft = pan.left + pan.x - event.clientX;
    viewport.scrollTop = pan.top + pan.y - event.clientY;
  }, { capture:true,signal });
  for (const kind of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) {
    window.addEventListener(kind, event => {
      if (pan?.id !== event.pointerId) return;
      if (kind==='lostpointercapture' && event.target!==viewport)return;
      if (pan.dragging)event.stopImmediatePropagation();
      finishPan(kind!=='pointerup');
    }, { capture: true, signal });
  }
  window.addEventListener('blur',()=>finishPan(true),{signal});
  window.addEventListener('keydown',event=>{
    if(!pan||event.key!=='Escape')return;
    event.preventDefault();event.stopImmediatePropagation();finishPan(true);
  },{capture:true,signal});
  function nearestMeasurementPoint(slot:Page,point:{x:number;y:number},omit?:unknown):{x:number;y:number} {
    const content=list(slot.snapshot?.pages)[0];
    let found=point,distance=8/Math.max(.05,slot.scale*(value(slot.info.userUnit)||1));
    const boxes=[pageBox(slot),...list(content?.textBlocks).map(block=>block.bounds),...list(content?.annotations)
      .filter(annotation=>annotation.id!==omit && annotation.screenVisible!==false && !['Popup','Redact'].includes(stringValue(annotation.subtype)))
      .map(annotation=>annotation.rect)];
    for (const box of boxes) {
      if (!isBox(box)) continue;
      const [left,bottom,right,top]=box;
      for (const [x,y] of [[left,bottom],[right,bottom],[right,top],[left,top]] as const) {
        const separation=Math.hypot(point.x-x,point.y-y);
        if (separation>distance) continue;
        found={x:x,y:y};
        distance=separation;
      }
    }
    return found;
  }
  const drawing = bindPdfAnnotationDrawing(viewport, signal, event => {
    const stage = event.target instanceof Element ? event.target.closest<HTMLElement>('.pdf-stage') : undefined;
    const slot = slots[Number(stage?.dataset.page) - 1];
    if (!slot || !stage) return;
    const rect = stage.getBoundingClientRect();
    const turn = viewRotation;
    const fromClient = (point: MouseEvent) => pointOnPage(slot,
      Math.max(rect.left, Math.min(rect.right, point.clientX)),
      Math.max(rect.top, Math.min(rect.bottom, point.clientY)),rect,turn);
    const unit=value(slot.info.userUnit)||1;
    return {stage,page:slot.number,bounds:pageBox(slot),unit,scale:slot.scale*unit,
      point:fromClient(event),fromClient,toPaper:point=>screenPoint(slot,point.x,point.y),snap:point=>nearestMeasurementPoint(slot,point)};
  }, {
    instructions:local(['单击加点，单击起点或双击闭合。退格移除末点，Esc 取消。','Click to add points. Click the start or double-click to close. Backspace removes the last point. Esc cancels.']),
    minimum:local(['至少需要三个不同的顶点。','Add at least three distinct vertices.']),
    invalid:local(['顶点必须围成一个有面积的区域。','The vertices must enclose an area.']),
    line:(length,angle)=>Number(length.toFixed(1))+' pt · '+Number(angle.toFixed(1))+'°',
    widget:(width,height,snapping)=>`${Number(width.toFixed(1))} × ${Number(height.toFixed(1))} pt · `+
      local(snapping ? ['已吸附到 6 pt 网格','Snapped to a 6 pt grid'] : ['Shift 吸附网格','Shift to snap to the grid']),
    measurement:({length,area},calibration,message)=>[
      `${Number(length.toFixed(3))} ${calibration.unit}`,
      area===undefined ? '' : `${Number(area.toFixed(3))} ${calibration.unit}²`,
      `72 ${local(['页面单位','page units'])} = ${Number((72*calibration.unitPerPoint).toPrecision(8))} ${calibration.unit}`,
      message ?? local(['按住 Alt 吸附到几何角点','Hold Alt to snap to geometry corners']),
    ].filter(Boolean).join(' · '),
  });
  let drawingPlacement: Caption | undefined;
  let cancelInkErasing:(()=>void)|undefined;
  type DrawingParameters=Parameters<typeof drawing>;
  const drawAnnotation=Object.assign((...args:[DrawingParameters[0],DrawingParameters[1],selection?:DrawingParameters[2],
    ended?:DrawingParameters[3],preview?:DrawingParameters[4],label?:Caption,shape?:PdfShapePreview,calibration?:PdfDrawingCalibration])=>{
    const [mode,finish,selection,ended,preview,label,shape,calibration]=args;
    cancelInkErasing?.();
    clearMarkup();
    clearHover();
    drawing(mode,finish,selection,escaped=>{
      drawingPlacement=undefined;
      ended?.(escaped);
      options.drawingChanged?.(escaped?'escape':'finish');
    },preview,shape,calibration);
    drawingPlacement=label;
    options.drawingChanged?.();
  },{cancel:drawing.cancel});
  let annotationFrame: AbortController | undefined;
  function clearAnnotationFrame(): void {
    annotationFrame?.abort();
    annotationFrame = undefined;
    viewport.querySelector('.pdf-widget-transform, .pdf-annotation-transform')?.remove();
  }
  function textBaselines(slot:Page,include:(item:Fields)=>boolean):PdfGuidePositions {
    const positions:PdfGuidePositions={x:[],y:[]};
    for (const item of list(list(slot.snapshot?.pages)[0]?.textItems)) {
      if (item.ocrBlock || item.writingMode===1 || item.paintsVisibleInk===false || !include(item)) continue;
      const matrix=item.transform;
      if (!isMatrix(matrix)) continue;
      const [a,b,, ,x,y]=matrix;
      const inline=x/slot.width,block=1-y/slot.height;
      if (Math.abs(b)<.0001 && Math.abs(a)>.0001 && block>=0 && block<=1) positions.y.push(block);
      if (Math.abs(a)<.0001 && Math.abs(b)>.0001 && inline>=0 && inline<=1) positions.x.push(inline);
    }
    return positions;
  }
  function pageAlignmentGuides(slot:Page, kind:'image'|'annotation'|'text', own:unknown, cancellation:AbortSignal) {
    const content=list(slot.snapshot?.pages)[0];
    const available:{x:number;y:number}[][]=[];
    const add=(box:unknown)=>{
      if (!isBox(box)) return;
      const a=onPaper(slot,box[0],box[1]), b=onPaper(slot,box[2],box[3]);
      if (Math.max(a.x,b.x)>=0 && Math.min(a.x,b.x)<=1 && Math.max(a.y,b.y)>=0 && Math.min(a.y,b.y)<=1) available.push([a,b]);
    };
    for (const block of list(content?.textBlocks)) {
      if (kind!=='text' || !(own instanceof Set && own.has(block.id))) add(block.bounds);
    }
    for (const annotation of list(content?.annotations)) {
      if (annotation.screenVisible!==false && !['Popup','Redact'].includes(stringValue(annotation.subtype))
        && (kind!=='annotation' || own!==annotation.id)) add(annotation.rect);
    }
    for (const image of list(content?.images)) {
      const matrix=image.transform;
      if (kind==='image' && own===pdfObjectKey('image',image) || !isMatrix(matrix)) continue;
      const [a,b,c,d,e,f]=matrix;
      const points=[{x:e,y:f},{x:e+a,y:f+b},{x:e+c,y:f+d},{x:e+a+c,y:f+b+d}]
        .map(point=>({x:point.x/slot.width,y:1-point.y/slot.height}));
      available.push(points);
    }
    const baselines=textBaselines(slot,item=>kind!=='text' || !(own instanceof Set && own.has(item.textBlockId)));
    return pdfAlignmentGuides(slot.surface,available,baselines,()=>pdfGeometryPreferences(app),cancellation);
  }
  function markupStillOverText(slot:Page, quadPoints:unknown):boolean {
    if (!isList(quadPoints) || !quadPoints.length || quadPoints.length%8 || !quadPoints.every(Number.isFinite)) return true;
    const paper=list(slot.snapshot?.pages)[0];
    if (!paper) return true;
    const runs=list(paper.textItems).flatMap(item=>{
      const quad=pdfTextMarkupQuad(item,0,stringValue(item.text).length);
      if (!quad) return [];
      const x=quad.map(point=>point.x),y=quad.map(point=>point.y);
      return [{left:Math.min(...x),right:Math.max(...x),bottom:Math.min(...y),top:Math.max(...y)}];
    });
    for (let index=0;index<quadPoints.length;index+=8) {
      const segment=quadPoints.slice(index,index+8);
      if (!isQuad(segment)) return true;
      const [x1,y1,x2,y2,x3,y3,x4,y4]=segment;
      const near=onPaper(slot,(x1+x3)/2,(y1+y3)/2),far=onPaper(slot,(x2+x4)/2,(y2+y4)/2);
      for (const step of [.23,.5,.77]) {
        const x=(near.x+(far.x-near.x)*step)*slot.width;
        const y=(1-near.y-(far.y-near.y)*step)*slot.height;
        if (!runs.some(run=>x>=run.left-1 && x<=run.right+1 && y>=run.bottom-1 && y<=run.top+1)) return false;
      }
    }
    return true;
  }
  function highlightAnnotation(slot: Page, annotation: Fields) {
    clearAnnotationFrame();
    viewport.querySelector('.pdf-selected-annotation')?.remove();
    const box = annotation.calloutBox ?? annotation.rect;
    if (!isBox(box)) return;
    const outline = element('div', 'pdf-selected-annotation');
    outline.dataset.annotationId = stringValue(annotation.id);
    outline.toggleAttribute('data-pdf-widget', annotation.subtype === 'Widget');
    outline.setAttribute('aria-hidden', 'true');
    const review=reviewStates.get(stringValue(annotation.ref));
    if (activeTool()==='annotation' && (review==='Completed' || review==='None')) {
      outline.removeAttribute('aria-hidden');
      const label=local(review==='Completed' ? ['已解决','Resolved'] : ['已重新打开','Reopened']);
      const status=element('span','pdf-annotation-review-state');
      status.setAttribute('role','status');
      status.dataset.pdfReviewState=review;
      status.append(icon(review==='Completed'?'check':'rotate-ccw'),element('span','',label));
      outline.append(status);
    }
    if (annotation.subtype==='Squiggly' && !markupStillOverText(slot,annotation.quadPoints)) {
      outline.removeAttribute('aria-hidden');
      const warning=element('span','pdf-markup-anchor-warning',local([
        '此批注保留原位置，已与当前文字错开。','This annotation keeps its original position and has moved out of alignment with the text.',
      ]));
      warning.setAttribute('role','status');
      outline.append(warning);
    }
    placeOnPaper(outline, slot, box);
    slot.surface.append(outline);
    const linked = activeTool()==='form' ? indexedWidgets.get(stringValue(annotation.id)) : undefined;
    const link = activeTool()==='link' && annotation.subtype==='Link';
    const move = options.moveAnnotation;
    const transform = options.transformWidget;
    const resizableStamp = activeTool()==='annotation' && annotation.subtype==='Stamp';
    const resizableFreeText = activeTool()==='annotation' && annotation.subtype==='FreeText'
      && /^\/Helv \d+(?:\.\d+)? Tf /u.test(stringValue(annotation.defaultAppearance))
      && /^[\u0000-\u00ff]*$/u.test(stringValue(annotation.contents)) && !annotation.richText && (!annotation.callout || !!annotation.calloutBox);
    const movable = link || activeTool()==='annotation' && ['Text','FreeText','Square','Circle','Line','Polygon','PolyLine','Ink','Stamp','Caret'].includes(stringValue(annotation.subtype));
    if ((!linked || !transform) && (!movable || !move) || !annotation.ref || value(annotation.flags) & (64 | 128)) return;
    const owner = new AbortController();
    const frameSignal = AbortSignal.any([owner.signal, signal]);
    const guides=pageAlignmentGuides(slot,'annotation',annotation.id,frameSignal);
    const labels = {
      grip: ([x, y]: readonly [number, number]) => {
        const horizontal = x === 0 ? local(['左', 'left']) : x === 1 ? local(['右', 'right']) : '';
        const vertical = y === 0 ? local(['下', 'bottom']) : y === 1 ? local(['上', 'top']) : '';
        const caption: Caption = link ? ['调整链接 · ','Resize link · ']
          : resizableStamp ? ['调整图章 · ','Resize stamp · '] : resizableFreeText ? ['调整文本框 · ','Resize text box · ']
            : ['调整字段 · ', 'Resize field · '];
        return local(caption) + [horizontal, vertical].filter(Boolean).join(' ');
      },
      shortcut: local(['Ctrl / ⌘ 等比，Alt / ⌥ 从中心，Shift 对齐网格',
        'Ctrl / ⌘ keep proportions, Alt / ⌥ resize from center, Shift snap to grid']),
    };
    const frame = pdfAnnotationTransformHandle(box, {
      onPaper: point => onPaper(slot, point.x, point.y),
      fromScreen: (x,y) => pointOnPage(slot, x, y),
      viewport, page:slot.stage,unit:value(slot.info.userUnit)||1,
      report:error=>app.alert(error),
      viewRotation: () => viewRotation + value(slot.info.rotation), signal: frameSignal,
      snap: points=>{
        const shift=guides.snap(points.map(point=>onPaper(slot,point.x,point.y)));
        const origin=nativePaperPoint(slot,0,0),end=nativePaperPoint(slot,shift.x,shift.y);
        return {x:end.x-origin.x,y:end.y-origin.y};
      },clearGuides:guides.clear,
    }, labels, async placement => {
      if (linked) await transform?.(linked.field,annotation,placement);
      else await move?.(slot.number,annotation,placement);
    },linked?'widget':link?'link':resizableStamp || resizableFreeText ? 'box':'comment');
    if (!frame) return;
    annotationFrame = owner;
    frame.element.toggleAttribute('data-pdf-link',link);
    frame.element.toggleAttribute('data-pdf-stamp',resizableStamp);
    frame.element.toggleAttribute('data-pdf-free-text',resizableFreeText);
    slot.surface.append(frame.element);
    const isLine=annotation.subtype==='Line';
    const isClosed=annotation.subtype==='Polygon';
    const isPolyline=annotation.subtype==='PolyLine';
    const callout=resizableFreeText && annotation.intent==='FreeTextCallout' && isList(annotation.callout) && annotation.callout.length===6;
    const originalVertices=activeTool()==='annotation' && !annotation.path
      ? callout ? pdfAnnotationVertices(annotation.callout,3) : isLine ? pdfAnnotationVertices(annotation.linePoints,2)
        : isClosed || isPolyline ? pdfAnnotationVertices(annotation.vertices,isClosed?3:2) : undefined
      : undefined;
    const repeated=isPolyline && originalVertices && originalVertices.length>2 && itemAt(originalVertices, 0).x===itemAt(originalVertices, originalVertices.length-1).x
      && itemAt(originalVertices, 0).y===itemAt(originalVertices, originalVertices.length-1).y;
    const vertices=repeated ? originalVertices.slice(0,-1) : originalVertices;
    const measurement=object(annotation.measurement);
    const editVertices=options.editAnnotationVertices;
    if (vertices && vertices.length<=128 && editVertices) {
      frame.element.append(pdfAnnotationVertexHandles(vertices,{
        signal:frameSignal,limit:pageBox(slot),toPaper:point=>onPaper(slot,point.x,point.y),
        capturePageTransform:()=>{
          const bounds=slot.stage.getBoundingClientRect(),rotation=viewRotation;
          return (x,y)=>pointOnPage(slot,x,y,bounds,rotation);
        },
        closed:Boolean(isClosed || repeated),
        snap:point=>nearestMeasurementPoint(slot,point,annotation.id),
        ...((typeof measurement.value==='number') && { measure: points=>{
          const x=value(measurement.unitPerPoint), y=value(measurement.verticalUnitPerPoint)*value(measurement.verticalToHorizontal)||x;
          const {length,area}=pdfMeasuredPath(repeated && points.length ? [...points,itemAt(points, 0)] : points,x,y);
          const amount=(isClosed ? area : length)*value(measurement.factor);
          const valid=Number.isFinite(amount) && amount>0;
          const ratio=stringValue(measurement.ratio);
          const notice=valid ? Number(amount.toPrecision(8))+' '+stringValue(measurement.unit).replace('^2','²')
            : local(['测量需要有效的边长和面积','The measurement needs valid geometry']);
          return {valid,text:[notice,ratio].filter(Boolean).join(' · ')};
        } }),
        ...(callout && { editable: index=>index===1 }),
        label:index=>callout ? local(['移动引线折点','Move callout elbow']) : isLine ? local(index===1 ? ['移动线条起点','Move line start'] : ['移动线条终点','Move line end'])
          : local(['调整顶点 ','Move vertex '])+index,
        commit:geometry=>editVertices(slot.number,annotation,repeated ? [...geometry,itemAt(geometry, 0),itemAt(geometry, 1)] : geometry),
      }));
    }
    const moveTarget = element('div', 'pdf-annotation-transform-hit');
    moveTarget.setAttribute('aria-hidden', 'true');
    placeOnPaper(moveTarget, slot, box);
    frame.element.prepend(moveTarget);
    if (resizableFreeText && freeText && writeFreeText && !(value(annotation.flags)&512)) {
      const properties=stringValue(annotation.defaultAppearance);
      const size=Number(/\/Helv (\d+(?:\.\d+)?) Tf /u.exec(properties)?.[1])||12;
      // Keep the perimeter as the object movement target and reserve the interior for text.
      const entry=button(local(['编辑文本框文字','Edit text box text']),()=>app.act(()=>freeText.open({
        surface:slot.surface,locate:node=>placeOnPaper(node,slot,box),
        fontSize:size*(value(slot.info.userUnit)||1)/slot.width*100,
        value:stringValue(annotation.contents),anchor:entry,
        write:text=>writeFreeText({operation:'updateFreeTextAnnotation',pageNumber:slot.number,annotationId:annotation.id,text}),
      })),undefined,'pdf-free-text-input-target');
      moveTarget.append(entry);
    }
    if (linked) {
      const field=linked.field;
      // Adjacent grips are half a side apart. Use the surface's inline
      // container so the hit radius also follows zoom and split-pane resize.
      const [x0,y0,x1,y1]=box;
      const spacing=Math.min(x1-x0,y1-y0)*(value(slot.info.userUnit)||1)*50/slot.width;
      frame.element.style.setProperty('--pdf-widget-grip-gap',spacing+'cqw');
      const name=stringValue(field.name);
      const caption=stringValue(field.alternateName)||name;
      const type=local(pdfFieldTypeCaption(field));
      const count=list(field.widgets).length;
      const label=element('span','pdf-widget-transform-label', caption);
      label.dataset.fieldName=name;
      label.dataset.fieldType=stringValue(field.type);
      label.append(element('small','pdf-widget-transform-type',type));
      label.title=[caption,name===caption?'':name,type,count>1 ? local(['共享字段，'+count+' 处实例','Shared field, '+count+' widgets']) : '']
        .filter(Boolean).join(' · ');
      const labelAnchor = onPaper(slot, box[0], box[3]);
      label.style.left = labelAnchor.x * 100 + '%';
      label.style.top = labelAnchor.y * 100 + '%';
      frame.element.append(label);
      if (transform) viewport.addEventListener('keydown',event=>{
        if (event.defaultPrevented || event.isComposing || event.ctrlKey || event.metaKey || event.altKey
          || (event.target!==viewport && !(event.target instanceof Node && frame.element.contains(event.target)))
          || !frame.element.isConnected || frame.element.hasAttribute('data-pdf-image-dragging')
          || current!==slot.number || activeTool()!=='form') return;
        const selected=options.objectSelection?.()?.fieldWidgets;
        if (selected?.length!==1 || selected[0]?.widget.id!==annotation.id) return;
        const dx=event.key==='ArrowLeft' ? -1 : event.key==='ArrowRight' ? 1 : 0;
        const dy=event.key==='ArrowUp' ? -1 : event.key==='ArrowDown' ? 1 : 0;
        if (!dx && !dy) return;
        event.preventDefault();
        event.stopPropagation();
        // Translate a visible point back to the PDF crop box. Both file and
        // view quarter turns participate, independent of the zoom factor.
        const step=event.shiftKey ? 10 : 1;
        const size=paperSize(slot);
        const native=(x:number,y:number)=>{
          const p=turned(x/size.width,y/size.height,(360-viewRotation)%360);
          return nativePaperPoint(slot,p.x,p.y);
        };
        const a=native(0,0),b=native(dx*step,dy*step);
        const [left,bottom,right,top]=box;
        app.act(()=>transform(field,annotation,{x:left+(b.x-a.x),y:bottom+(b.y-a.y),width:right-left,height:top-bottom}));
      },{signal:frameSignal});
    }
    moveTarget.addEventListener('pointerdown', event => {
      if (event.button !== 0 || viewport.hasAttribute('data-pdf-drawing')
        || event.target instanceof Element && event.target.closest('.pdf-free-text-input-target')
        || linked && (event.ctrlKey || event.metaKey)) return;
      const target = annotationAtPoint(list(slot.snapshot?.pages)[0], pointOnPage(slot,event.clientX,event.clientY));
      if (target?.id === annotation.id) frame.move(event);
    }, { signal: frameSignal });
  }
  function paintSelectedFieldWidgets(slot:Page, entries?:readonly PdfSelectedWidget[]):void {
    viewport.querySelectorAll('.pdf-group-widget').forEach(node=>node.remove());
    if (activeTool()!=='form' || !entries?.length) return;
    for (const {widget} of entries.slice(0,-1)) {
      const box=pdfWidgetBox(widget);
      if (!box) continue;
      const outline=element('div','pdf-group-widget');
      outline.dataset.widgetId=stringValue(widget.id);
      outline.setAttribute('aria-hidden','true');
      placeOnPaper(outline,slot,box);
      slot.surface.append(outline);
    }
  }
  function selectedFieldWidgets(slot:Page,content:Fields|undefined,hit:Fields|undefined,
    area: {x:number;y:number;width:number;height:number}|undefined,extend:boolean): PdfSelectedWidget[] {
    const previous=options.objectSelection?.();
    const current=previous?.page===slot.number && extend ? previous.fieldWidgets ?? [] : [];
    const selected=new Map(current.map(entry=>[entry.widget.id,entry]));
    for (const widget of area ? list(content?.annotations) : hit ? [hit] : []) {
      const linked=indexedWidgets.get(stringValue(widget.id));
      const box=pdfWidgetBox(widget);
      if (!linked?.field.terminal || !widget.ref || !box || widget.screenVisible===false || value(widget.flags)&(2|32|64|128)) continue;
      const [left,bottom,right,top]=box;
      if (area && (left<area.x || bottom<area.y || right>area.x+area.width || top>area.y+area.height)) continue;
      if (extend && selected.has(widget.id)) selected.delete(widget.id);
      else selected.set(widget.id,{field:linked.field,widget});
    }
    return [...selected.values()];
  }
  function paintAnnotationBatch(slot:Page,annotations=list(list(slot.snapshot?.pages)[0]?.annotations)):void {
    slot.surface.querySelectorAll('.pdf-group-annotation').forEach(node=>node.remove());
    const selection=options.annotationBatch?.();
    if (!selection?.size) return;
    const active=options.annotationSelection?.()?.id;
    for (const annotation of annotations) {
      const box=annotation.rect;
      if (annotation.id===active || !selection.has(stringValue(annotation.id)) || annotation.screenVisible===false
        || !isBox(box)) continue;
      const outline=element('div','pdf-group-annotation');
      outline.setAttribute('aria-hidden','true');
      placeOnPaper(outline,slot,box);
      slot.surface.append(outline);
    }
  }
  function editableBatchAnnotation(item:Fields):boolean {
    return Boolean(item.ref && pdfWidgetBox(item) && item.screenVisible!==false && !(value(item.flags)&(2|32|64|128))
      && !['Link','Popup','Redact','Widget'].includes(stringValue(item.subtype)));
  }
  function beginAnnotationBatch():void {
    const batch=options.annotationBatch?.();
    if (!batch || activeTool()!=='annotation') return;
    viewport.focus({preventScroll:true});
    drawAnnotation('annotation-batch',({page,points})=>{
      const slot=slots[page-1];
      if (!slot) return;
      const first=points[0],last=points.at(-1);
      if(!first||!last)return;
      const left=Math.min(first.x,last.x),right=Math.max(first.x,last.x);
      const bottom=Math.min(first.y,last.y),top=Math.max(first.y,last.y);
      const selected=list(list(slot.snapshot?.pages)[0]?.annotations).filter(item=>{
        if (!editableBatchAnnotation(item)) return false;
        const box=pdfWidgetBox(item);
        return !!box && box[0]>=left && box[1]>=bottom && box[2]<=right && box[3]<=top;
      });
      batch.clear();
      for (const item of selected) batch.add(stringValue(item.id));
      const annotation=selected.at(-1);
      current=page;options.select(page);controls();
      options.picked?.({page,...(annotation !== undefined && { annotation })});
      if (annotation) highlightAnnotation(slot,annotation);
      else {clearAnnotationFrame();viewport.querySelector('.pdf-selected-annotation')?.remove()}
      for (const visiblePage of visible) paintAnnotationBatch(visiblePage);
    });
  }
  function showAnnotation(annotation: Fields): void {
    const slot = slots[value(annotation.pageNumber) - 1];
    if (!slot) return;
    const rect = annotation.rect;
    const offset = isBox(rect)
      ? Math.min(screenPoint(slot, rect[0], rect[1]).y, screenPoint(slot, rect[2], rect[3]).y) : 0;
    jump(slot.number, Math.max(0, offset - .12));
    highlightAnnotation(slot, annotation);
    for (const page of visible) paintAnnotationBatch(page);
  }
  function paperCoordinates(slot: Page, point: { x:number; y:number }) {
    const paper = onPaper(slot,point.x,point.y);
    return { x:paper.x*slot.width, y:(1-paper.y)*slot.height };
  }
  function imageAtPoint(slot: Page, content: Fields | undefined, point: { x:number; y:number }) {
    const paper = paperCoordinates(slot,point);
    return selectableGraphics(slot,content).findLast(item=>item.kind==='image' && !item.transparent && pdfImageContains(item.value,paper)
      && (!item.clips.length || glyphTester && pdfPointInClips(glyphTester,item.clips,paper.x,paper.y)))?.value;
  }
  function annotationAtPoint(content: Fields | undefined, point: { x:number; y:number }, tool = activeTool()) {
    if (tool === 'content' || tool === 'fill') return;
    return list(content?.annotations).findLast(item => {
      const rect = item.rect;
      if (!annotationForTool(tool,item.subtype) || item.screenVisible===false || value(item.flags)&(2|32) || !isBox(rect)) return false;
      if (tool==='annotation' && !item.path) {
        const slot=slots[value(content?.pageNumber)-1];
        const scale=slot ? slot.scale*(value(slot.info.userUnit)||1) : 1;
        const radius=object(item.borderEffect).style==='C' ? 3+4*value(object(item.borderEffect).intensity) : 0;
        const stroke=value(object(item.borderStyle).width)||1;
        const tolerance=Math.max(stroke/2,5/scale)+radius;
        if (item.subtype==='Ink' && isList(item.inkList) && item.inkList.length) {
          return item.inkList.some(path=>{
            const vertices=pdfAnnotationVertices(path,1);
            return vertices && hitPdfVertexPath(vertices,point,tolerance,false,false);
          });
        }
        if (item.subtype==='Circle' && rect[2]>rect[0] && rect[3]>rect[1]) {
          const x=(point.x-(rect[2]+rect[0])/2)/((rect[2]-rect[0])/2+tolerance);
          const y=(point.y-(rect[3]+rect[1])/2)/((rect[3]-rect[1])/2+tolerance);
          return Math.hypot(x,y)<=1;
        }
        const line=item.subtype==='Line';
        const vertices=line ? pdfAnnotationVertices(item.linePoints,2)
          : item.subtype==='Polygon' || item.subtype==='PolyLine' ? pdfAnnotationVertices(item.vertices) : undefined;
        if (vertices) return hitPdfVertexPath(vertices,point,tolerance,item.subtype==='Polygon' && isList(item.interiorColor),
          !line && item.subtype!=='PolyLine');
        if (['Highlight','Underline','StrikeOut','Squiggly'].includes(stringValue(item.subtype))) {
          const points=pdfAnnotationVertices(item.quadPoints,4);
          if (points && points.length%4===0) {
            for (let at=0;at<points.length;at+=4) {
              const quad=points.slice(at,at+4);
              const center=quad.reduce((sum,p)=>({x:sum.x+p.x/4,y:sum.y+p.y/4}),{x:0,y:0});
              const around=(p:typeof point)=>Math.atan2(p.y-center.y,p.x-center.x);
              quad.sort((a,b)=>around(a)-around(b));
              if (hitPdfVertexPath(quad,point,1/scale,true)) return true;
            }
            return false;
          }
        }
      }
      return point.x>=rect[0] && point.x<=rect[2] && point.y>=rect[1] && point.y<=rect[3];
    });
  }
  function graphicAboveImage(slot: Page, content: Fields | undefined, point: { x:number; y:number }, image?: Fields) {
    if (textOnly() || !content || !glyphTester) return;
    const paper = paperCoordinates(slot,point);
    const candidate = pdfPathAt(glyphTester,graphicsPaths(content),paper.x,paper.y,slot.scale);
    const imageSource = object(image?.editTarget);
    if (candidate && (!image || typeof image.paintOrder === 'number' && value(candidate.paintOrder)>image.paintOrder
        || Boolean(candidate.formName) && image.inPageResources === false && !image.formPath
        || image.paintOrder === undefined && candidate.streamObjectNumber===imageSource.streamObjectNumber
          && value(candidate.operatorIndex)>value(imageSource.operatorIndex))) return candidate;
    return undefined;
  }
  let imageFrame: AbortController | undefined;
  let imageCrop:ReturnType<typeof mountPdfImageCrop>;
  let closeSignatureAppearance:(()=>void)|undefined;
  let vectorEdit:AbortController|undefined;
  function selectedVector():{slot:Page;shape:PdfHitShape}|undefined {
    const selection=options.objectSelection?.();
    if (!selection?.path || (selection.objects?.length ?? 0)>1) return;
    const slot=slots[selection.page-1];
    const content=list(slot?.snapshot?.pages)[0];
    if (!slot || !content) return;
    const shape=graphicsPaths(content).find(item=>pdfObjectKey('path',item.source)===pdfObjectKey('path',selection.path));
    if (shape && editablePdfVector(shape)) return {slot,shape};
    return undefined;
  }
  function toggleVectorEdit(commit:(page:number,target:Fields,points:number[])=>Promise<void>):void {
    if (vectorEdit) { vectorEdit.abort();return }
    const selected=selectedVector();
    if (activeTool()!=='content' || !selected || signal.aborted) return;
    const {slot,shape}=selected;
    const owner=new AbortController();vectorEdit=owner;
    const frame=mountPdfVectorEditor(shape,{
      signal:AbortSignal.any([owner.signal,signal]),
      project:point=>({x:point.x/slot.width,y:1-point.y/slot.height}),
      locate:(x,y)=>paperCoordinates(slot,pointOnPage(slot,x,y)),
      label:(control,index)=>local(control ? ['曲线控制点 ','Curve control point '] : ['路径顶点 ','Path vertex '])+index,
      commit:points=>commit(slot.number,shape.source,points),report:error=>app.alert(error),close:()=>owner.abort(),
    });
    if (!frame) {vectorEdit=undefined;owner.abort();return}
    const active=AbortSignal.any([owner.signal,signal]);
    active.addEventListener('abort',()=>{vectorEdit=undefined;frame.remove();options.drawingChanged?.()},{once:true});
    slot.surface.append(frame);
    frame.querySelector('button')?.focus({preventScroll:true});
    options.drawingChanged?.();
  }
  function clearImageFrame(): void {
    imageFrame?.abort();
    imageFrame = undefined;
    viewport.querySelector('.pdf-image-transform:not([data-pdf-placement-preview])')?.remove();
  }
  function stageSignatureAppearance(placement:PdfPagePlacement,url:string,apply:(position:PdfPlacement)=>Promise<void>):void {
    placement.anchor.remove();
    const page=slots[placement.page-1];
    if (!page || signal.aborted) return;
    const slot=page;
    closeSignatureAppearance?.();
    clearImageFrame();
    const lifetime=new AbortController();
    const draftSignal=AbortSignal.any([signal,lifetime.signal]);
    const [x,y,r,t]=placement.box;
    let position={x,y,width:r-x,height:t-y,rotation:0,flipX:false};
    let frameOwner:AbortController|undefined;
    let root:HTMLElement|undefined;
    const finish=()=>lifetime.abort();
    closeSignatureAppearance=finish;
    const actions=element('div','pdf-signature-placement-actions');
    actions.setAttribute('role','toolbar');
    actions.setAttribute('aria-label',local(['签名外观预览','Signature appearance preview']));
    const status=element('output');
    const cancel=button(local(['取消签名外观','Cancel signature appearance']),()=>{finish();viewport.focus({preventScroll:true})},'x');
    const confirm=button(local(['应用签名外观','Apply signature appearance']),()=>app.act(async()=>{
      if (draftSignal.aborted) return;
      confirm.disabled=true;
      try {await apply(position);finish()}
      finally {confirm.disabled=false}
    }),'check');
    actions.append(status,cancel,confirm);
    slot.stage.append(actions);
    viewport.setAttribute('data-pdf-signature-placement','');
    const asPage=(point:{x:number;y:number})=>paperCoordinates(slot,point);
    function mount():void {
      frameOwner?.abort();root?.remove();
      frameOwner=new AbortController();
      const active=AbortSignal.any([draftSignal,frameOwner.signal]);
      const native=pdfImagePlacementMatrix(position);
      const a=asPage(native.transformPoint({x:0,y:0})),b=asPage(native.transformPoint({x:1,y:0})),c=asPage(native.transformPoint({x:0,y:1}));
      const transform=[b.x-a.x,b.y-a.y,c.x-a.x,c.y-a.y,a.x,a.y];
      const guides=pageAlignmentGuides(slot,'image',undefined,active);
      const frame=pdfImageTransformHandle({editTarget:{draft:true},editablePlacement:position,transform}, {
        onPaper:point=>({x:point.x/slot.width,y:1-point.y/slot.height}),
        fromScreen:(x,y)=>asPage(pointOnPage(slot,x,y)),viewport,page:slot.stage,signal:active,
        unit:value(slot.info.userUnit)||1,viewRotation:()=>viewRotation,report:error=>app.alert(error),
        preview:url,persistentPreview:true,
        snap:points=>{
          const next=guides.snap(points.map(point=>({x:point.x/slot.width,y:1-point.y/slot.height})));
          return {x:next.x*slot.width,y:-next.y*slot.height};
        },clearGuides:guides.clear,
      },{
        grip:([u,v])=>local(['调整签名外观尺寸','Resize signature appearance'])+` · ${u}, ${v}`,
        rotate:local(['旋转签名外观','Rotate signature appearance']),rotateHint:local(['Shift 吸附到 15°','Shift snaps to 15°']),
        shortcut:local(['Ctrl / ⌘ 等比缩放','Ctrl / ⌘ keeps proportions']),
      },async change=>{
        position={x:value(change.x),y:value(change.y),width:value(change.width),height:value(change.height),
          rotation:value(change.rotation),flipX:change.flipX===true};
        mount();
      });
      if (!frame) return finish();
      root=frame.element;
      const outline=root.querySelector('svg > polygon');
      outline?.classList.add('pdf-signature-placement-body');
      outline?.addEventListener('pointerdown',event=>{
        if (!(event instanceof PointerEvent)) return;
        event.stopPropagation();frame.move(event);
      },{signal:active});
      const unit=value(slot.info.userUnit)||1;
      const pt=(amount:number)=>Number((amount*unit).toFixed(1));
      status.value=`${pt(position.width)} × ${pt(position.height)} pt · ${Number(position.rotation.toFixed(1))}°`;
      slot.surface.append(root);
    }
    draftSignal.addEventListener('abort',()=>{
      closeSignatureAppearance=undefined;
      frameOwner?.abort();root?.remove();actions.remove();viewport.removeAttribute('data-pdf-signature-placement');
    },{once:true});
    window.addEventListener('keydown',event=>{
      if (event.isComposing || event.key!=='Escape' || viewport.hasAttribute('data-pdf-object-drag')) return;
      event.preventDefault();event.stopImmediatePropagation();finish();viewport.focus({preventScroll:true});
    },{signal:draftSignal,capture:true});
    mount();
    confirm.focus({preventScroll:true});
  }
  function highlightImage(slot: Page, image?: Fields): void {
    clearImageFrame();
    const transform=options.transformImage;
    if (!image || !transform || imageCrop) return;
    const imageKey = pdfObjectKey('image',image);
    const owner = new AbortController();
    const frameSignal = AbortSignal.any([owner.signal,signal]);
    const guides=pageAlignmentGuides(slot,'image',imageKey,frameSignal);
    const frame=pdfImageTransformHandle(image,{pageWidth:slot.width,onPaper:point=>({ x:point.x/slot.width, y:1-point.y/slot.height }),
      fromScreen:(x,y)=>paperCoordinates(slot,pointOnPage(slot,x,y)),signal:frameSignal,
      viewport,page:slot.stage,unit:value(slot.info.userUnit)||1,
      report:error=>app.alert(error),
      snap:points=>{
        const shift=guides.snap(points.map(point=>({x:point.x/slot.width,y:1-point.y/slot.height})));
        return {x:shift.x*slot.width,y:-shift.y*slot.height};
      },clearGuides:guides.clear,
      ...optionalField('preview', imageKey && slot.imagePreviews?.get(imageKey)), viewRotation: () => viewRotation}, {
        rotate:local(['旋转图片','Rotate image']), rotateHint:local(['Shift 吸附到 15°','Shift snaps to 15°']),
        grip: ([u,v]) => local(itemAt<Caption>(itemAt<readonly Caption[]>([
          [['调整图片左下角','Resize image from bottom left'], ['调整图片下边','Resize image from bottom'], ['调整图片右下角','Resize image from bottom right']],
          [['调整图片左边','Resize image from left'], ['调整图片尺寸','Resize image'], ['调整图片右边','Resize image from right']],
          [['调整图片左上角','Resize image from top left'], ['调整图片上边','Resize image from top'], ['调整图片右上角','Resize image from top right']],
        ] as const, 2*v), 2*u)),
        shortcut: local(['Ctrl / ⌘ 等比，Alt / ⌥ 从中心，Shift 对齐网格',
          'Ctrl / ⌘ keep proportions, Alt / ⌥ resize from center, Shift snap to grid']),
      },placement=>transform(slot.number,image,placement));
    if (!frame) return;
    imageFrame = owner;
    slot.surface.append(frame.element);
    const active=()=>!frameSignal.aborted && editingText() && options.objectSelection?.()?.page===slot.number
      && pdfObjectKey('image',options.objectSelection?.()?.image)===imageKey;
    if(context && editingText() && options.editing) {
      const sizes=pdfImageDimensions(object(image.editablePlacement),value(slot.info.userUnit)||1,local,
        placement=>app.act(async()=>{if(active()) await transform(slot.number,image,placement)}));
      context.settings.append(sizes);
      refreshContext();
      frameSignal.addEventListener('abort',()=>sizes.remove(),{once:true});
      mountPdfImageTools(slot.stage,frame.element,frameSignal,local,{
        ...optionalField('crop', options.cropImage && (()=>{if(active()) options.cropImage?.(slot.number,image)})),
        ...optionalField('replace', options.replaceImage && (anchor=>{if(active()) options.replaceImage?.(anchor,slot.number,image)})),
        exit:()=>{if(active()) { clearImageFrame();options.picked?.({page:slot.number});viewport.focus({preventScroll:true}) }},
      });
    }
    slot.stage.addEventListener('pointerdown',event=>{
      if (!(event.target instanceof Element) || event.ctrlKey || event.metaKey || event.altKey
          || viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing')
          || event.target.closest('button,input,textarea,select,a,[contenteditable],.pdf-popup-note')) return;
      const content = list(slot.snapshot?.pages)[0];
      const point = pointOnPage(slot,event.clientX,event.clientY);
      const candidate = imageAtPoint(slot,content,point);
      if (!imageKey || pdfObjectKey('image',candidate) !== imageKey || annotationAtPoint(content,point)
          || glyphAt(slot,point) || graphicAboveImage(slot,content,point,candidate)) return;
      const targetSpan = event.target.closest<HTMLElement>('[data-office-pdf-text]');
      if (targetSpan && !glyphTargets.get(targetSpan)) return;
      frame.move(event);
    },{signal:frameSignal});
  }
  let textBlockFrame: AbortController | undefined;
  function clearTextBlockFrame(): void {
    textBlockFrame?.abort();
    textBlockFrame = undefined;
    viewport.querySelector('.pdf-text-block-transform')?.remove();
    viewport.querySelectorAll('.pdf-group-text-block').forEach(node=>node.remove());
  }
  function textBlockForRun(slot: Page, run?: Fields) {
    if (typeof run?.textBlockId !== 'string') return;
    const page = list(slot.snapshot?.pages)[0];
    const block = list(page?.textBlocks).find(item => item.id === run.textBlockId);
    const bounds = block?.bounds;
    if (!block || !isBox(bounds)) return;
    return { block, bounds: bounds };
  }
  function highlightTextBlock(slot:Page,run?:Fields,group?:readonly Fields[]): void {
    clearTextBlockFrame();
    const transform = options.transformTextBlock;
    if (!options.editing || !editingText() || snapshot.pdfCertifiedAnnotationsOnly === true || !transform || inlineText?.owns(slot.surface)) return;
    const target = textBlockForRun(slot,run);
    if (!target || target.block.canMove !== true && target.block.canResize !== true) return;
    const {block}=target;
    const blocks=group?.length ? group : [block];
    const grouped=blocks.length>1;
    const bounds=grouped ? pdfGroupBox(blocks) : target.bounds;
    const owned=new Set(blocks.map(item=>item.id));
    const peerBounds=list(list(slot.snapshot?.pages)[0]?.textBlocks).flatMap(item=>
      !owned.has(item.id) && isBox(item.bounds) ? [item.bounds] : []);
    const groupOutlines=blocks.flatMap(item=>{
      if (!grouped || !isBox(item.bounds)) return [];
      const frame=element('div','pdf-group-text-block');
      frame.setAttribute('aria-hidden','true');
      frame.dataset.blockAngle=String(value(item.rotation));
      // Draw each native baseline and cap height inside the common move frame.
      const [x,y,u,v]=item.bounds;
      const p=onPaper(slot,x,y),q=onPaper(slot,u,v);
      const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
      svg.setAttribute('viewBox','0 0 1000 1000');
      svg.setAttribute('preserveAspectRatio','none');
      for(const run of list(list(slot.snapshot?.pages)[0]?.textItems)) {
        if(run.textBlockId!==item.id)continue;
        const quad=pdfTextMarkupQuad(run,0,stringValue(run.text).length);
        if(!quad)continue;
        const poly=document.createElementNS(svg.namespaceURI,'polygon');
        poly.setAttribute('points',[0,1,3,2].map(index=>{
          const {x,y}=itemAt(quad, index);
          return [1000*(x/slot.width-Math.min(p.x,q.x))/Math.abs(p.x-q.x),
            1000*(1-y/slot.height-Math.min(p.y,q.y))/Math.abs(p.y-q.y)].join(',');
        }).join(' '));
        svg.append(poly);
      }
      if(svg.childElementCount)frame.append(svg);
      slot.surface.append(frame);
      return [{frame,box:item.bounds}];
    });
    const appearance = object(run?.editorAppearance);
    const ink = appearance.color;
    const color = numbers(ink) && ink.length === 3
      ? 'rgb(' + ink.map(channel=>Math.round(channel*255)).join(',') + ')' : undefined;
    textBlockFrame = new AbortController();
    const frameSignal=AbortSignal.any([textBlockFrame.signal,signal]);
    const guides=pageAlignmentGuides(slot,'text',owned,frameSignal);
    const baselines=textBaselines(slot,item=>owned.has(item.textBlockId));
    const original=onPaper(slot,bounds[0],bounds[1]);
    const frame = createPdfTextBlockTransform({
      surface:slot.surface,
      block: { bounds, canMove: blocks.every(item=>item.canMove===true), canResize:blocks.length===1 && block.canResize===true,
        canRotate:blocks.length===1 && block.canRotate===true,rotation:value(block.rotation), minimumHeight:value(block.minimumHeight) },
      ...((!grouped && typeof block.text === 'string') && { preview: {text:block.text,
        fontFamily:stringValue(appearance.fontName ?? run?.fontName),fontSize:value(run?.fontSize),
        fontWeight:appearance.bold===true ? 700 : 400,fontStyle:appearance.italic===true ? 'italic' : 'normal',
        ...(color !== undefined && { color }), ...(typeof appearance.opacity==='number' && { opacity:appearance.opacity }),
        lineHeight:value(block.lineHeight),
      } }),
      toPaper: (x,y) => onPaper(slot,x,y), fromScreen: (x,y) => pointOnPage(slot,x,y),
      unit:value(slot.info.userUnit)||1,
      displayUnit:()=>pdfGeometryPreferences(app).unit,
      commit: change => transform(slot.number,blocks,change),
      snapMove: ([l,b,r,t])=>{
        const first=onPaper(slot,l,b);
        const shift=guides.snap([first,onPaper(slot,r,t)],{
          x:baselines.x.map(x=>x+first.x-original.x),y:baselines.y.map(y=>y+first.y-original.y),
        });
        const origin=nativePaperPoint(slot,0,0),end=nativePaperPoint(slot,shift.x,shift.y);
        return {x:end.x-origin.x,y:end.y-origin.y};
      },
      clearGuides:guides.clear,
      moving:(box,draft)=>{
        const dx=box[0]-bounds[0],dy=box[1]-bounds[1];
        const siblings=groupOutlines.map(({frame,box})=>{
          const position:PdfCropBox=[box[0]+dx,box[1]+dy,box[2]+dx,box[3]+dy];
          placeOnPaper(frame,slot,position);
          return position;
        });
        if (!draft || !dx && !dy) return;
        const overlap=(grouped ? siblings : [box]).some(rect=>peerBounds.some(peer=>Math.min(rect[2],itemAt(peer, 2))-Math.max(rect[0],itemAt(peer, 0))>.5
          && Math.min(rect[3],itemAt(peer, 3))-Math.max(rect[1],itemAt(peer, 1))>.5));
        if (overlap) return local(['与相邻正文重叠','Overlaps nearby text']);
        return undefined;
      },
      labels: {
        move: local(['移动文字块', 'Move text block']),
        resizeStart: local(['调整文字块起始边界', 'Resize text block from start']),
        resizeEnd: local(['调整文字块结束边界', 'Resize text block from end']),
        resizeTop:local(['调整文字块上边界','Resize text block from top']),
        resizeBottom:local(['调整文字块下边界','Resize text block from bottom']),
        rotate:local(['旋转文字块','Rotate text block']),
        resizeHint:local(['拖动改框，Ctrl / ⌘ 拖动缩放字形','Drag to resize the box. Ctrl / ⌘ drag to scale the glyphs.']),
        glyphScale:local(['缩放字形','Scale glyphs']),
        overflow:local(['文字超出框的高度','Text exceeds the box height']),
      },
      signal: frameSignal,
    });
    slot.surface.append(frame);
    if(grouped)mountPdfGroupTools(slot.stage,frame,frameSignal,blocks,local,(x,y)=>screenPoint(slot,x,y),(x,y)=>{
      const p=turned(x,y,(360-viewRotation)%360);
      return nativePaperPoint(slot,p.x,p.y);
    },offsets=>app.act(()=>transform(slot.number,blocks,{},offsets)));
  }
  function activeGraphics(slot: Page): readonly PdfObjectPick[] {
    const selection=options.objectSelection?.();
    return selection?.page===slot.number ? selection.objects ?? [] : [];
  }
  function extendedTextBlocks(slot:Page,content:Fields|undefined,run:Fields|undefined,area:Fields|undefined): Fields[] {
    const available=list(content?.textBlocks).filter(item=>item.canMove===true && isList(item.bounds) && item.bounds.length===4);
    const previous=options.objectSelection?.();
    const current=previous?.page===slot.number ? previous.textBlocks ?? [textBlockForRun(slot,previous.text)?.block] : [];
    const keys=new Set(current.map(block=>block?.id).filter(Boolean));
    const candidates=available.filter(item=>{
      if (!area) return item.id===run?.textBlockId;
      if(!isBox(item.bounds))return false;
      const [left,bottom,right,top]=item.bounds;
      return left>=value(area.x) && bottom>=value(area.y) && right<=value(area.x)+value(area.width) && top<=value(area.y)+value(area.height);
    });
    if (!area && candidates[0] && keys.has(candidates[0].id)) {
      keys.delete(candidates[0].id);
      return available.filter(item=>keys.has(item.id));
    }
    for (const item of candidates) keys.delete(item.id);
    return [...available.filter(item=>keys.has(item.id)),...candidates];
  }
  function paintGraphicSelection(slot: Page, objects: readonly PdfObjectPick[]) {
    viewport.querySelectorAll('.pdf-object-selection').forEach(node=>node.remove());
    for (const item of objects) {
      if (item.kind==='image' && objects.length===1) continue;
      const frame=element('div','pdf-object-selection');
      frame.dataset.kind=item.kind;
      frame.setAttribute('aria-hidden','true');
      placeGraphicBounds(frame,slot,item.bounds);
      slot.surface.append(frame);
    }
  }
  function placeGraphicBounds(frame:HTMLElement,slot:Page,[left,bottom,right,top]:PdfPickBox): void {
    Object.assign(frame.style,{
      left:left/slot.width*100+'%', top:(1-top/slot.height)*100+'%',
      width:(right-left)/slot.width*100+'%', height:(top-bottom)/slot.height*100+'%',
    });
  }
  function chosenObject(slot:Page): PdfObjectPick | undefined {
    const selection=options.objectSelection?.();
    if (selection?.page!==slot.number) return;
    const key=selection.objects?.at(-1)?.key ?? pdfObjectKey('image',selection.image)
      ?? pdfObjectKey('path',selection.path) ?? pdfObjectKey('form',selection.form);
    return selectableGraphics(slot).find(item=>item.key===key);
  }
  function updateObjectClipOutline():void {
    viewport.querySelectorAll('.pdf-object-clip-overlay').forEach(node=>node.remove());
    const slot=slots[current-1];
    if (!slot || !options.showObjectClips?.() || activeTool()!=='content') return;
    const object=chosenObject(slot);
    if (object) slot.surface.append(pdfObjectClipOverlay(object,slot.width,slot.height));
  }
  function expandGroups(available:PdfObjectPick[],picked:PdfObjectPick[]) {
    const groups=new Set(picked.map(item=>item.value.groupId).filter(Boolean));
    if (!groups.size) return picked;
    return available.filter(item=>groups.has(item.value.groupId) || picked.includes(item));
  }
  function locateObject(page:number,key:string): boolean {
    const slot=slots[page-1];
    if (!slot || signal.aborted || activeTool()!=='content') return false;
    const item=selectableGraphics(slot).find(item=>item.key===key);
    if (!item) return false;
    const y=1-item.bounds[3]/slot.height;
    jump(page,Math.max(0,y-.12));
    clearTextBlockFrame();
    clearAnnotationFrame();
    viewport.querySelectorAll('.pdf-area-selection,.pdf-selected-annotation').forEach(node=>node.remove());
    window.getSelection()?.removeAllRanges();
    highlightImage(slot,item.kind==='image'?item.value:undefined);
    const objects=expandGroups(selectableGraphics(slot),[item]);
    paintGraphicSelection(slot,objects);
    options.picked?.({page,objects,...(objects.length===1 ? {[item.kind]:item.value} : {})});
    updateObjectClipOutline();
    return true;
  }
  if (options.editing) {
    viewport.setAttribute('aria-keyshortcuts','Alt+ArrowLeft Alt+ArrowRight');
    viewport.addEventListener('keydown',event=>{
      if (event.target!==viewport || !event.altKey || event.metaKey || event.ctrlKey || event.shiftKey
          || event.isComposing || !['ArrowLeft','ArrowRight'].includes(event.key)) return;
      const slot=slots[current-1];
      if (!slot) return;
      const focused=nextPdfObject(selectableGraphics(slot),activeGraphics(slot),event.key==='ArrowLeft' ? -1 : 1);
      if (!focused) return;
      event.preventDefault();
      viewport.querySelectorAll('.pdf-area-selection, .pdf-selected-annotation').forEach(node=>node.remove());
      window.getSelection()?.removeAllRanges();
      const objects=expandGroups(selectableGraphics(slot),[focused]);
      paintGraphicSelection(slot,objects);
      highlightImage(slot,focused.kind==='image' ? focused.value : undefined);
      clearTextBlockFrame();
      options.picked?.({page:slot.number,objects,...(objects.length===1 ? {[focused.kind]:focused.value}:{})});
    },{signal});
  }
  type TextPoint = { node:Text; offset:number; glyphOffset?:number };
  function verticalTextPoint(stage:HTMLElement, x:number, y:number): TextPoint | undefined {
    if (!stage.hasAttribute('data-pdf-vertical-page')) return;
    const slot=slots[Number(stage.dataset.page)-1];
    if (!slot) return;
    const bounds=slot.stage.getBoundingClientRect();
    const page=turned((x-bounds.left)/Math.max(1,bounds.width),(y-bounds.top)/Math.max(1,bounds.height),(360-viewRotation)%360);
    const px=page.x*slot.width,py=(1-page.y)*slot.height;
    for (const span of [...stage.querySelectorAll<HTMLElement>('[data-pdf-vertical-text]')].reverse()) {
      const node=span.firstChild;
      if (!(node instanceof Text)) continue;
      for (const {start,end,points} of verticalText.get(span) ?? []) {
        const [x0,y0,x1,y1,,,x3,y3]=points;
        const ax=x1-x0,ay=y1-y0,bx=x3-x0,by=y3-y0,det=ax*by-ay*bx;
        if (Math.abs(det)<1e-6) continue;
        const dx=px-x0,dy=py-y0;
        const u=(dx*by-dy*bx)/det,v=(ax*dy-ay*dx)/det;
        if (u>=0 && u<=1 && v>=0 && v<=1) return {node,offset:v<.5 ? start : end,glyphOffset:start};
      }
    }
    return undefined;
  }
  function transformedTextPoint(stage:HTMLElement,span:HTMLElement,x:number,y:number,useAdvances=false):TextPoint|undefined {
    const node=span.firstChild,item=textTargets.get(span),slot=slots[Number(stage.dataset.page)-1];
    if (!slot || !(node instanceof Text) || !item || !isGlyphRun(item.advances) ||
        item.writingMode===1 || !isMatrix(item.transform)) return;
    const [a,b,c,d,e,f]=item.transform;
    // A horizontal CID may expand to several code points in the text layer.
    // Position both selection ends from the original glyph advances in that case.
    if(!useAdvances && a>0 && d>0 && Math.abs(b)+Math.abs(c)<.0001 && !isList(item.compoundGlyphRanges)) return;
    const det=a*d-b*c;
    if(Math.abs(det)<1e-8) return;
    const bounds=stage.getBoundingClientRect();
    const paper=turned((x-bounds.left)/Math.max(1,bounds.width),(y-bounds.top)/Math.max(1,bounds.height),(360-viewRotation)%360);
    const distance=((paper.x*slot.width-e)*d-((1-paper.y)*slot.height-f)*c)/det;
    const advances=item.advances;
    if(advances.map(g=>g[0]).join('')!==node.data || advances.some(g=>g[1]<0)) return;
    let start=0,position=0;
    for(const [i,[text,width]] of advances.entries()){
      const end=start+text.length;
      if (distance<=position+width || i===advances.length-1) {
        const [first,last]=wholeGlyphRange(item,node.data,start,end);
        return {node,offset:distance-position<width/2?first:last,glyphOffset:first};
      }
      position+=width;
      start=end;
    }
    return undefined;
  }
  function textPoint(stage:HTMLElement,x:number,y:number,closest:boolean): TextPoint | undefined {
    const hit=document.elementFromPoint(x,y);
    const link=!options.editing && hit?.closest('[data-pdf-link]');
    let targetSpan=hit?.closest<HTMLElement>('.pdf-text span');
    if (link) {
      // Widget appearances can overlap a page text run under a Link. Prefer
      // actual page glyphs and resolve both drag ends by their advances.
      const candidates=document.elementsFromPoint(x,y).filter((e):e is HTMLElement=>
        e instanceof HTMLElement && stage.contains(e) && e.matches('.pdf-text span'));
      targetSpan=candidates.find(span=>!['annotation-appearance','generated-annotation-appearance']
        .includes(stringValue(object(textTargets.get(span)?.contentSource).kind))) ?? candidates[0];
    }
    if(targetSpan && stage.contains(targetSpan) && !targetSpan.hasAttribute('data-pdf-nonpainting-text')) {
      // With a format brush, the target can be narrower than the browser's
      // caret rounding. Use the glyph advances for both ends of a painted range.
      const transformed=transformedTextPoint(stage,targetSpan,x,y,Boolean(link)||viewport.hasAttribute('data-pdf-format-brush'));
      if(transformed)return transformed;
    }
    if (!options.editing && !targetSpan) {
      const vertical=verticalTextPoint(stage,x,y);
      if (vertical) return vertical;
    }
    const range=document.caretRangeFromPoint(x,y);
    const target=range?.startContainer;
    if (range && target instanceof Text && stage.contains(target) && target.parentElement?.closest('.pdf-text')
        && !target.parentElement?.closest('[data-pdf-nonpainting-text], [data-pdf-vertical-text]')
        && (options.editing || targetSpan?.contains(target))) {
      return {node:target,offset:range.startOffset};
    }
    if (!closest) return;
    const slot=slots[Number(stage.dataset.page)-1];
    if (!slot) return;
    const bounds=slot.stage.getBoundingClientRect();
    const page=turned((x-bounds.left)/Math.max(1,bounds.width),(y-bounds.top)/Math.max(1,bounds.height),(360-viewRotation)%360);
    const px=page.x*slot.width,py=(1-page.y)*slot.height;
    let found: {node:Text;fraction:number;distance:number}|undefined;
    const clamp=(number:number)=>Math.max(0,Math.min(1,number));
    for (const span of stage.querySelectorAll<HTMLElement>('.pdf-text span:not([data-pdf-nonpainting-text], [data-pdf-vertical-text])')) {
      const node=span.firstChild, item=textTargets.get(span);
      if (!(node instanceof Text) || !item) continue;
      const quad=pdfTextMarkupQuad(item,0,node.length);
      if (!quad) continue;
      const [a,b,c]=quad;
      const ax=b.x-a.x,ay=b.y-a.y,bx=c.x-a.x,by=c.y-a.y,det=ax*by-ay*bx;
      if (Math.abs(det)<1e-6) continue;
      const dx=px-a.x,dy=py-a.y;
      const fraction=clamp((dx*by-dy*bx)/det), across=clamp((ax*dy-ay*dx)/det);
      const distance=Math.hypot(dx-fraction*ax-across*bx,dy-fraction*ay-across*by);
      if (found && distance>=found.distance) continue;
      found={node,fraction,distance};
    }
    if (!found) return;
    const {node,fraction}=found;
    const index=Math.round(node.length*fraction);
    const segment=readingGraphemeSegmenter.segment(node.data).containing(index);
    return {node,offset:segment && index-segment.index>=segment.segment.length/2 ? segment.index+segment.segment.length
      : segment?.index ?? index};
  }
  function resumeText(slot:Page):void {
    const pending=waitingForText;
    if(!pending || pending.page!==slot.number || signal.aborted || !activateText)return;
    const span=slot.surface.querySelector<HTMLElement>('[data-pdf-search-run="'+pending.index+'"]');
    if(!span && !slot.surface.querySelector('.pdf-text'))return;
    waitingForText=undefined;
    if(!span || span.textContent!==pending.text || !span.firstChild || !span.hasAttribute('data-pdf-inline-text-target')) {
      app.alert(local(pdfNativeEditNotice(span ? textTargets.get(span) : undefined)
        ?? ['这一段无法直接改字，请选择可编辑的原文。','This run is unavailable for inline editing.']));
      return;
    }
    window.getSelection()?.setBaseAndExtent(span.firstChild,pending.start,span.firstChild,pending.end);
    span.scrollIntoView({block:'nearest',inline:'nearest'});
    activateText(span);
  }
  if (inlineText) {
    const selector = '[data-pdf-inline-text-target]';
    function activate(span: HTMLElement, pointer?: MouseEvent): void {
      const stage = span.closest<HTMLElement>('.pdf-stage');
      const slot = slots[Number(stage?.dataset.page) - 1];
      const run = editablePdfInlineRun(textTargets.get(span));
      if (!slot || !run || !editingText() || viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing')) return;
      const selection = window.getSelection();
      const range = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
      const node = span.firstChild;
      const hit = pointer && stage ? textPoint(stage, pointer.clientX, pointer.clientY, true) : undefined;
      const cursor = hit?.node === node ? hit?.offset ?? run.text.length : run.text.length;
      const withinRun = range && range.startContainer === node && range.endContainer === node;
      const start = withinRun ? range.startOffset : cursor;
      const end = withinRun ? range.endOffset : cursor;
      selection?.removeAllRanges();
      options.picked?.({ page: slot.number, text: run });
      clearImageFrame();
      clearTextBlockFrame();
      const target = run.writingMode===1 ? undefined : textBlockForRun(slot,run);
      const sourcePage=pdfInlinePage(list(slot.snapshot?.pages)[0]);
      const layoutForRun=(page:PdfInlinePage,text:string,multiline=false)=>{
        const items=page.textItems;
        const match=items.find(item=>samePdfEditorNode(item.editTarget,run.editTarget)) ?? (multiline ? items.find(item=>item.textBlockId===target?.block.id) : undefined);
        if (!match) return;
        if (multiline && typeof match.textBlockId==='string') {
          const runs=items.filter(item=>item.textBlockId===match.textBlockId)
            .map(item=>({item,start:value(item.textBlockStart)})).sort((left,right)=>left.start-right.start);
          if (runs.length && runs.every(({item,start})=>text.slice(start,start+item.text.length)===item.text)) {
            return {width:slot.width,height:slot.height,runs};
          }
        } else if (match.text===text) {
          return {width:slot.width,height:slot.height,runs:[{item:match,start:0}]};
        }
        return undefined;
      };
      const offset = typeof run.textBlockStart === 'number' && Number.isSafeInteger(run.textBlockStart) ? run.textBlockStart : 0;
      const mixedRuns = target?.block.canEditInlineRanges === true
        ? list(list(slot.snapshot?.pages)[0]?.textItems).filter(item => item.textBlockId === target.block.id)
          .sort((left, right) => value(left.textBlockStart) - value(right.textBlockStart)).map(editablePdfInlineRun)
        : undefined;
      const runs = mixedRuns?.filter(item => item !== undefined);
      const blockText=target?.block.text;
      const mixed = typeof blockText==='string' && runs && runs.length===mixedRuns?.length && runs.every((item,index)=>{
        const start=value(item.textBlockStart);
        const prior=runs[index-1];
        const end=prior ? value(prior.textBlockStart)+prior.text.length : 0;
        return start>=end && /^[ \n]*$/u.test(blockText.slice(end,start)) && blockText.slice(start,start+item.text.length)===item.text;
      }) ? runs.map((item,index)=>{
        const prior=runs[index-1];
        const start=prior ? value(prior.textBlockStart)+prior.text.length : 0;
        const end=index===runs.length-1 ? blockText.length : value(item.textBlockStart)+item.text.length;
        return {...item,text:blockText.slice(start,end)};
      }) : undefined;
      if (target && isPdfInlineTarget(target.block.target) && (target.block.canEditText === true || mixed?.length) && typeof target.block.text === 'string') {
        const [left,bottom,right,top] = target.bounds;
        void inlineText?.open({ anchor: span, surface: slot.surface, pageNumber: slot.number, pageWidth:slot.width, run, sourcePage,
          layout:(page,value)=>layoutForRun(page,value,true),
          start: offset + start, end: offset + end, block: {
            text: target.block.text,
            start: onPaper(slot,left,top), end: onPaper(slot,right,top), bottom: onPaper(slot,left,bottom),
            lineHeight: value(target.block.lineHeight)*(value(slot.info.userUnit)||1)/slot.width*100,
            target: target.block.target, ...optionalField('runs', mixed), constrainedWidth: target.block.hasExplicitWidth === true,
            preserveGlyphPositions: target.block.preserveGlyphPositions===true,
          } });
        return;
      }
      void inlineText?.open({ anchor: span, surface: slot.surface, pageNumber: slot.number, run, start, end,
        sourcePage, layout:layoutForRun });
    }
    activateText=activate;
    viewport.addEventListener('focusin', event => {
      const target = event.target instanceof HTMLElement && event.target.matches(selector) ? event.target : undefined;
      const stage = target?.closest<HTMLElement>('.pdf-stage');
      const slot = slots[Number(stage?.dataset.page) - 1];
      if (!target?.matches(':focus-visible') || !slot || !editingText()) return;
      const text=textTargets.get(target);
      const block=activeTool()==='content' ? textBlockForRun(slot,text)?.block : undefined;
      current=slot.number;
      options.select(current);
      controls();
      options.picked?.(omitUndefined({page:current,text,textBlocks:block?.canMove===true ? [block] : undefined}));
      highlightTextBlock(slot,text);
    }, { signal });
    viewport.addEventListener('dblclick', event => {
      if (!editingText() || event.button !== 0 || !(event.target instanceof Element)) return;
      const target = event.target.closest<HTMLElement>(selector);
      if (!target) return;
      event.preventDefault();
      activate(target, event);
    }, { signal });
    viewport.addEventListener('keydown', event => {
      if (!editingText() || event.defaultPrevented || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
      const span = event.target instanceof HTMLElement && event.target.matches(selector) ? event.target : undefined;
      if (!span) return;
      if (event.key === 'Enter' || event.key === 'F2') {
        event.preventDefault();
        event.stopPropagation();
        activate(span);
      } else if (typeToEdit && event.key.length===1 && event.key!==' ') {
        event.preventDefault();
        event.stopPropagation();
        activate(span);
        const input=viewport.querySelector<HTMLInputElement|HTMLTextAreaElement>('.pdf-inline-text-input:focus');
        if(input) document.execCommand('insertText',false,event.key);
      } else if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        const entries = [...(span.parentElement?.querySelectorAll<HTMLElement>(selector) ?? [])];
        const next = entries[entries.indexOf(span) + (event.key === 'ArrowUp' ? -1 : 1)];
        if (!next) return;
        event.preventDefault();
        event.stopPropagation();
        span.tabIndex = -1;
        next.tabIndex = 0;
        next.focus({ preventScroll: true });
      }
    }, { signal });
  }
  type TextDrag = {
    stage: HTMLElement; pointer: number; origin: SurfacePoint; at: SurfacePoint; anchor: TextPoint;
    captured: boolean; frame?: number; last?: number; prior?: Range; word?: { start:number; end:number };
  };
  type SurfacePoint = { x: number; y: number };
  let textDrag: TextDrag | undefined;
  let markup: { kind:PdfTextMarkup; apply:(edits:Fields[])=>void; changed:()=>void } | undefined;
  type MarkupEdit={operation:'addTextMarkupAnnotation';pageNumber:number;markupType:PdfTextMarkup;
    quadPoints:number[];color?:number[];opacity?:number};
  let markupEdits:MarkupEdit[]=[];
  const readingWordSegmenter=new Intl.Segmenter(undefined,{granularity:'word'});
  const readingGraphemeSegmenter=new Intl.Segmenter(undefined,{granularity:'grapheme'});
  function readingWord(point:TextPoint): { start:number; end:number } | undefined {
    const segment=readingWordSegmenter.segment(point.node.data).containing(Math.min(point.glyphOffset ?? point.offset,point.node.length-1));
    return segment && segment.segment.trim() ? { start:segment.index, end:segment.index+segment.segment.length } : undefined;
  }
  function clearMarkup(): void {
    const prior=markup;
    markup=undefined;
    markupEdits=[];
    viewport.removeAttribute('data-pdf-markup');
    viewport.querySelectorAll('.pdf-text-markup-preview').forEach(node=>node.remove());
    prior?.changed();
  }
  function selectionMarkup(range:Range,kind:PdfTextMarkup) {
    const edits:MarkupEdit[]=[];
    for (const slot of slots) {
      const layer=slot.surface.querySelector('.pdf-text');
      if (!layer || !range.intersectsNode(layer)) continue;
      const quads:number[]=[];
      for (const span of layer.querySelectorAll<HTMLElement>('span:not([data-pdf-nonpainting-text])')) {
        if (!range.intersectsNode(span) || !(span.firstChild instanceof Text)) continue;
        const item=textTargets.get(span);
        if (!item) continue;
        const node=span.firstChild;
        const start=range.startContainer===node ? range.startOffset : 0;
        const end=range.endContainer===node ? range.endOffset : node.length;
        const quad=pdfTextMarkupQuad(item,...wholeGlyphRange(item,node.data,start,end),'annotation');
        if (!quad) continue;
        for (const p of quad) {
          const native=nativePaperPoint(slot,p.x/slot.width,1-p.y/slot.height);
          quads.push(native.x,native.y);
        }
      }
      if (quads.length) edits.push({ operation:'addTextMarkupAnnotation', pageNumber:slot.number, markupType:kind, quadPoints:quads,
        ...(kind==='Highlight' ? {} : {color:[.85,.23,.12],opacity:1}) });
    }
    return edits;
  }
  function readerSelection(): Range | undefined {
    const selection=window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed) return;
    const range=selection.getRangeAt(0);
    if (!range.startContainer.parentElement?.closest('.pdf-text') || !range.endContainer.parentElement?.closest('.pdf-text')) return;
    if (viewport.contains(range.startContainer) && viewport.contains(range.endContainer)) return range;
    return undefined;
  }
  if (!options.editing && (object(snapshot.pdfAccess).copy!==false || options.annotateReading)) {
    const toolbar=element('div','pdf-reading-selection-tools');
    toolbar.setAttribute('role','toolbar');
    toolbar.setAttribute('aria-label',local(['阅读选文工具','Reading selection tools']));
    let range:Range|undefined;
    let hideTimer=0;
    const sameRange=()=>{
      const current=readerSelection();
      return range && current && current.startContainer===range.startContainer && current.endContainer===range.endContainer
        && current.startOffset===range.startOffset && current.endOffset===range.endOffset;
    };
    function drop(): void {
      range=undefined;
      window.clearTimeout(hideTimer);
      toolbar.remove();
    }
    function place(): void {
      if (!range?.startContainer.isConnected || !sameRange()) { drop(); return }
      if(!placePdfTextTools(toolbar,viewport,Array.from(range.getClientRects())))drop();
    }
    const copy=button(local(['复制所选文字','Copy selected text']),()=>app.act(async()=>{
      if (range && sameRange()) await navigator.clipboard.writeText(selectedPdfText(range));
      drop();
    }),'copy');
    if (object(snapshot.pdfAccess).copy!==false) toolbar.append(copy);
    const markups=options.annotateReading ? ([
      ['Highlight',['高亮所选文字','Highlight selected text'],'highlighter'],
      ['Underline',['给所选文字加下划线','Underline selected text'],'underline'],
      ['StrikeOut',['给所选文字加删除线','Strike through selected text'],'strikethrough'],
      ['Squiggly',['给所选文字加波浪线','Squiggly underline selected text'],'waves'],
    ] as const).map(([kind,caption,icon])=>{
      const label=local(caption);
      const control=button(label,()=>{
        if (range && sameRange()) {
          const edits=selectionMarkup(range,kind);
          if (edits.length) options.annotateReading?.(edits);
        }
        drop();
      },icon);
      toolbar.append(control);
      return {label,icon,control};
    }) : [];
    function rangeContains(selection:Range, x:number,y:number): boolean {
      return Array.from(selection.getClientRects()).some(rect=>x>=rect.left&&x<=rect.right&&y>=rect.top&&y<=rect.bottom);
    }
    viewport.addEventListener('mousedown',event=>{
      const selection=readerSelection();
      if (event.button===2 && selection && rangeContains(selection,event.clientX,event.clientY)) event.preventDefault();
    },{capture:true,signal});
    viewport.addEventListener('contextmenu',event=>{
      if (!(event.target instanceof Element) || !event.target.closest('.pdf-text') || viewport.hasAttribute('data-pdf-pan')) return;
      let selection=readerSelection();
      if (!selection || !rangeContains(selection,event.clientX,event.clientY)) {
        const stage=event.target.closest<HTMLElement>('.pdf-stage');
        const point=stage && textPoint(stage,event.clientX,event.clientY,false);
        const word=point && readingWord(point);
        if (!point || !word) return;
        window.getSelection()?.setBaseAndExtent(point.node,word.start,point.node,word.end);
        selection=readerSelection();
      }
      if (!selection) return;
      event.preventDefault();
      range=selection.cloneRange();
      toolbar.remove();
      const canCopy=object(snapshot.pdfAccess).copy!==false;
      app.popups.menu(new DOMRect(event.clientX,event.clientY,1,1),[
        {label:canCopy ? local(['复制所选文字','Copy selected text']) : local(['复制受 PDF 权限限制','Copy restricted by PDF permissions']),
          icon:'copy',shortcut:window.navigator.platform.includes('Mac')?'⌘C':'Ctrl+C',disabled:!canCopy,run:()=>copy.click()},
        ...markups.map(({label,icon,control},index)=>({label,icon,separated:index===0,run:()=>control.click()})),
      ]);
    },{signal});
    toolbar.addEventListener('pointerdown',event=>event.preventDefault(),{signal});
    toolbar.addEventListener('pointerenter',()=>window.clearTimeout(hideTimer),{signal});
    toolbar.addEventListener('pointerleave',()=>{ hideTimer=window.setTimeout(drop,300) },{signal});
    viewport.addEventListener('pointermove',event=>{
      if (!range || !toolbar.isConnected || event.buttons) return;
      window.clearTimeout(hideTimer);
      if (!rangeContains(range,event.clientX,event.clientY)) hideTimer=window.setTimeout(drop,360);
    },{passive:true,signal});
    viewport.addEventListener('pointerup',event=>{
      if (event.button!==0) return;
      requestAnimationFrame(()=>{
        if (signal.aborted) return;
        const selection=readerSelection();
        if (!selection) return;
        window.clearTimeout(hideTimer);
        range=selection.cloneRange();
        document.body.append(toolbar);
        place();
      });
    },{signal});
    document.addEventListener('selectionchange',()=>{ if (range && !sameRange()) drop() },{signal});
    document.addEventListener('pointerdown',event=>{
      if (event.target instanceof Element && !toolbar.contains(event.target) && !event.target.closest('.menu')) drop();
    },{signal});
    viewport.addEventListener('scroll',()=>{ if (range) place() },{passive:true,signal});
    window.addEventListener('resize',()=>{ if (range) place() },{signal});
    window.addEventListener('keydown',event=>{
      if (event.key==='Escape' && range) drop();
    },{signal});
    signal.addEventListener('abort',drop,{once:true});
  }
  function paintMarkup(): void {
    viewport.querySelectorAll('.pdf-text-markup-preview').forEach(node=>node.remove());
    const selection=window.getSelection();
    const kind=markup?.kind;
    markupEdits=kind && selection?.rangeCount ? selectionMarkup(selection.getRangeAt(0),kind) : [];
    for (const edit of markupEdits) {
      const slot=slots[value(edit.pageNumber)-1];
      const quads=edit.quadPoints;
      if (!slot) continue;
      const namespace='http://www.w3.org/2000/svg';
      const overlay=document.createElementNS(namespace,'svg');
      overlay.classList.add('pdf-text-markup-preview');
      overlay.setAttribute('viewBox','0 0 1000 1000');
      overlay.setAttribute('preserveAspectRatio','none');
      overlay.setAttribute('aria-hidden','true');
      const position=(x:number,y:number)=>{
        const point=screenPoint(slot,x,y);
        return `${point.x*1000},${point.y*1000}`;
      };
      for (let index=0; index<quads.length; index+=8) {
        const quad=quads.slice(index,index+8);
        if (kind==='Highlight') {
          const shape=document.createElementNS(namespace,'polygon');
          shape.setAttribute('points',[0,2,6,4].map(corner=>position(itemAt(quad, corner),itemAt(quad, corner+1))).join(' '));
          overlay.append(shape);
        } else if (kind) {
          const shape=document.createElementNS(namespace,'path');
          const {points,width}=pdfTextMarkupLine(kind,quad);
          shape.setAttribute('d',points.map(([x,y],offset)=>(offset===0 ? 'M' : 'L')+position(x,y)).join(' '));
          const channels=numbers(edit.color) ? edit.color.map(channel=>channel*255) : [];
          if (channels.length===3) shape.style.stroke=`rgb(${channels.join(' ')})`;
          shape.style.strokeWidth=String(width*slot.scale*(value(slot.info.userUnit)||1));
          shape.style.strokeOpacity=String(value(edit.opacity));
          overlay.append(shape);
        }
      }
      slot.stage.append(overlay);
    }
  }
  function textStageAt(x: number, y: number, fallback?: HTMLElement): HTMLElement | undefined {
    const bounds = viewport.getBoundingClientRect();
    const cx = Math.min(bounds.right - 1, Math.max(bounds.left + 1, x));
    const cy = Math.min(bounds.bottom - 1, Math.max(bounds.top + 1, y));
    const current = document.elementFromPoint(cx, cy)?.closest<HTMLElement>('.pdf-stage:not([hidden])');
    if (current?.querySelector('.pdf-text')) return current;
    let nearest: { stage: HTMLElement; distance: number } | undefined;
    for (const slot of visible) {
      if (slot.stage.hidden || !slot.stage.querySelector('.pdf-text')) continue;
      const box = slot.stage.getBoundingClientRect();
      if (box.bottom <= bounds.top || box.top >= bounds.bottom || box.right <= bounds.left || box.left >= bounds.right) continue;
      const distance = Math.hypot(Math.max(box.left - cx, cx - box.right, 0), Math.max(box.top - cy, cy - box.bottom, 0));
      if (!nearest || distance < nearest.distance) nearest = { stage: slot.stage, distance };
    }
    return nearest?.stage ?? fallback;
  }
  function paintTextDrag(drag: TextDrag, now: number): void {
    delete drag.frame;
    if (textDrag !== drag || !drag.anchor.node.isConnected) return;
    const bounds = viewport.getBoundingClientRect();
    const speed = (point: number, from: number, to: number) => {
      const edge = 24;
      const offset = point < from + edge ? point - from - edge : Math.max(0, point - to + edge);
      return offset === 0 ? 0 : Math.sign(offset) * Math.min(1000, Math.max(60, Math.abs(offset / edge) * 1000));
    };
    const elapsed = Math.min(50, now - (drag.last ?? now)) / 1000;
    drag.last = now;
    const previous = [viewport.scrollLeft, viewport.scrollTop];
    const x = speed(drag.at.x, bounds.left, bounds.right);
    const y = speed(drag.at.y, bounds.top, bounds.bottom);
    viewport.scrollBy({ left: x * elapsed, top: y * elapsed, behavior: 'instant' });
    const stage = textStageAt(drag.at.x, drag.at.y, drag.stage);
    const end = stage && textPoint(stage, drag.at.x, drag.at.y, true);
    if (end && drag.word) {
      const forward=drag.anchor.node===end.node ? end.offset>=drag.word.start
        : Boolean(drag.anchor.node.compareDocumentPosition(end.node)&Node.DOCUMENT_POSITION_FOLLOWING);
      const boundary=readingWord(end);
      window.getSelection()?.setBaseAndExtent(drag.anchor.node,forward?drag.word.start:drag.word.end,end.node,
        (forward?boundary?.end:boundary?.start)??end.offset);
    } else if (end) window.getSelection()?.setBaseAndExtent(drag.anchor.node, drag.anchor.offset, end.node, end.offset);
    if (markup) paintMarkup();
    if ((x || y) && (!elapsed || previous[0] !== viewport.scrollLeft || previous[1] !== viewport.scrollTop)) {
      drag.frame = requestAnimationFrame(frame => paintTextDrag(drag, frame));
    }
  }
  function finishTextDrag(restore = false): void {
    const drag = textDrag;
    if (!drag) return;
    textDrag = undefined;
    if (drag.frame !== undefined) cancelAnimationFrame(drag.frame);
    if (drag.captured && viewport.hasPointerCapture(drag.pointer)) viewport.releasePointerCapture(drag.pointer);
    if (restore && drag.captured) {
      const selection = window.getSelection();
      selection?.removeAllRanges();
      if (drag.prior?.startContainer.isConnected && drag.prior.endContainer.isConnected) selection?.addRange(drag.prior);
    }
  }
  if (!options.editing) {
    viewport.addEventListener('pointerdown',event=>{
      const link=event.target instanceof Element && event.target.closest('[data-pdf-link]');
      linkPress=link && event.button===0 ? {control:link,pointer:event.pointerId,x:event.clientX,y:event.clientY,moved:false} : undefined;
    },{capture:true,signal});
    for (const kind of ['pointermove','pointerup'] as const) viewport.addEventListener(kind,event=>{
      if (linkPress?.pointer===event.pointerId && Math.hypot(event.clientX-linkPress.x,event.clientY-linkPress.y)>=4) linkPress.moved=true;
    },{capture:true,signal});
    viewport.addEventListener('click',event=>{
      const suppressed=event.detail>0 && event.target instanceof Node && linkPress?.moved && linkPress.control.contains(event.target);
      linkPress=undefined;
      if (!suppressed) return;
      event.preventDefault();
      event.stopImmediatePropagation();
    },{capture:true,signal});
  }
  viewport.addEventListener('pointerdown',event=>{
    finishTextDrag();
    if (event.button!==0 || options.editing && event.detail>1 || !(event.target instanceof HTMLElement) || viewport.hasAttribute('data-pdf-pan')
      || ['form','fill','link'].includes(activeTool())) return;
    const stage=event.target.closest<HTMLElement>('.pdf-stage');
    const span=event.target.closest('.pdf-text span') ?? (!options.editing && stage && event.target.closest('[data-pdf-link]')
      ? document.elementsFromPoint(event.clientX,event.clientY).find(node=>stage.contains(node) && node.matches('.pdf-text span')) : undefined);
    if (!stage || !span && (options.editing || !event.target.closest('.pdf-text'))) return;
    const anchor=textPoint(stage,event.clientX,event.clientY,Boolean(span));
    const selection = window.getSelection();
    if (anchor) {
      const at = { x: event.clientX, y: event.clientY };
      textDrag = { stage, pointer: event.pointerId, origin: at, at, anchor, captured: false,
        ...(selection?.rangeCount && { prior: selection.getRangeAt(0).cloneRange() }) };
    }
  },{signal});
  viewport.addEventListener('mousedown',event=>{
    if (options.editing || event.button!==0) return;
    if (!textDrag) {
      if (!(event.target instanceof Element) || !event.target.closest('.pdf-text') || viewport.hasAttribute('data-pdf-pan')) return;
      event.preventDefault();
      const selected=window.getSelection();
      if (selected?.anchorNode && viewport.contains(selected.anchorNode)) selected.removeAllRanges();
      return;
    }
    const {node,offset,glyphOffset}=textDrag.anchor;
    if (event.detail!==2) {
      if (glyphOffset!==undefined) {
        event.preventDefault();
        viewport.focus({preventScroll:true});
        window.getSelection()?.collapse(node,offset);
      }
      return;
    }
    const word=readingWord(textDrag.anchor);
    if (!word) return;
    event.preventDefault();
    textDrag.word=word;
    window.getSelection()?.setBaseAndExtent(node,word.start,node,word.end);
  },{capture:true,signal});
  // A painter often targets a single narrow glyph. A plain click still has
  // zero travel and must not reuse a previous range.
  const textDragThreshold=()=>viewport.hasAttribute('data-pdf-format-brush')?1:4;
  viewport.addEventListener('pointermove',event=>{
    const drag=textDrag;
    if (!drag || drag.pointer!==event.pointerId || !(event.buttons&1) || !drag.anchor.node.isConnected) return;
    if (!drag.captured) {
      if (Math.hypot(event.clientX - drag.origin.x, event.clientY - drag.origin.y) < textDragThreshold()) return;
      try { viewport.setPointerCapture(event.pointerId) } catch { /* Pointer capture requires a live device event. */ }
      drag.captured = true;
    }
    event.preventDefault();
    drag.at = { x: event.clientX, y: event.clientY };
    drag.frame ??= requestAnimationFrame(frame => paintTextDrag(drag, frame));
  },{signal});
  viewport.addEventListener('pointerup', event => {
    const drag = textDrag;
    if (drag?.captured && event.pointerId === drag.pointer) {
      drag.at = { x: event.clientX, y: event.clientY };
      if (drag.frame !== undefined) cancelAnimationFrame(drag.frame);
      paintTextDrag(drag, performance.now());
    }
    if (markup && event.button===0 && event.target instanceof Element && (drag || event.target.closest('.pdf-stage'))) {
      event.preventDefault();
      event.stopImmediatePropagation();
      const edits=markupEdits;
      const tool=markup;
      finishTextDrag();
      clearMarkup();
      window.getSelection()?.removeAllRanges();
      if (edits.length) tool.apply(edits);
      else app.alert(local(['请选择可读取的文字，或使用区域高亮。','Select readable text or use Highlight area.']));
      return;
    }
    finishTextDrag();
  }, { signal });
  for (const type of ['pointercancel', 'lostpointercapture'] as const) viewport.addEventListener(type, event => {
    if (event.pointerId!==textDrag?.pointer || type==='lostpointercapture' && (event.target!==viewport || viewport.hasPointerCapture(event.pointerId))) return;
    if (markup && textDrag) clearMarkup();
    finishTextDrag(true);
  }, { signal });
  window.addEventListener('blur', () => finishTextDrag(true), { signal });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !textDrag?.captured && !markup) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    finishTextDrag(true);
    clearMarkup();
  }, { capture: true, signal });
  window.addEventListener('keydown',event=>{
    if (event.key!=='Escape' || event.isComposing || event.defaultPrevented || activeTool()!=='link'
      || event.target instanceof Element && event.target.closest('dialog[open],.menu,[contenteditable],textarea,input')) return;
    event.preventDefault();
    event.stopPropagation();
    options.exitLinkMode?.();
  },{signal});
  signal.addEventListener('abort', () => finishTextDrag(), { once: true });
  signal.addEventListener('abort', clearMarkup, { once:true });
  let pointer: { stage: HTMLElement; id: number; x: number; y: number; onText: boolean } | undefined;
  const separateControl = '.pdf-popup-note, .pdf-page-widget, [data-pdf-form-action], .pdf-image-transform-handle, .pdf-image-rotate-handle, .pdf-image-crop-editor, .pdf-image-crop-actions, .pdf-image-quick, .pdf-text-block-transform-handle, .pdf-page-crop, .pdf-annotation-vertex, .pdf-vector-point, .pdf-free-text-input-target, .pdf-free-text-editor';
  let hover: {key:string;slot:Page;outline?:HTMLElement}|undefined;
  let hoverFrame:number|undefined;
  let hoverPoint:PointerEvent|undefined;
  function clearHover() {
    if (hoverFrame!==undefined) cancelAnimationFrame(hoverFrame);
    hoverFrame=undefined;
    hoverPoint=undefined;
    if (!hover) return;
    hover.outline?.remove();
    delete hover.slot.stage.dataset.pdfHoverCursor;
    hover=undefined;
  }
  function paintHover() {
    hoverFrame=undefined;
    const event=hoverPoint;
    const tool=activeTool();
    if (!event || !(event.target instanceof Element) || event.target.closest(separateControl+', .pdf-inline-text')
      || viewport.matches('[data-pdf-pan],[data-pdf-drawing],[data-pdf-cropping],[data-pdf-markup],[data-pdf-object-drag]')) {
      commentPopups.hover();
      return clearHover();
    }
    const stage=event.target.closest<HTMLElement>('.pdf-stage');
    const slot=slots[Number(stage?.dataset.page)-1];
    const content=list(slot?.snapshot?.pages)[0];
    if (!slot || !content) { commentPopups.hover(); return clearHover() }
    const point=pointOnPage(slot,event.clientX,event.clientY);
    const annotation=annotationAtPoint(content,point,tool);
    if (tool==='annotation') commentPopups.hover(slot.stage,stringValue(annotation?.id));
    const candidateRect=annotation?.rect;
    const annotationRect=isBox(candidateRect)
      ? candidateRect : undefined;
    let graphic:PdfObjectPick|undefined;
    if (!annotationRect && editingText() && !event.target.closest('[data-pdf-inline-text-target]')) {
      const image=imageAtPoint(slot,content,point);
      const path=graphicAboveImage(slot,content,point,image);
      if ((image || path) && !glyphAt(slot,point)) graphic=selectableGraphics(slot,content).find(item=>item.value===(path??image));
    }
    const key=annotationRect ? stringValue(annotation?.id) : graphic?.key;
    if (!key || options.annotationSelection?.()?.id===key) return clearHover();
    if (chosenObject(slot)?.key===key) {
      // A selected image already has its frame. Keep its interior move
      // cursor without adding a second outline over the actual handles.
      if (graphic?.kind!=='image' || !slot.surface.querySelector('.pdf-image-transform')) return clearHover();
      if (hover?.key===key && hover.slot===slot && !hover.outline) return;
      clearHover();
      slot.stage.dataset.pdfHoverCursor='move';
      hover={key,slot};
      return;
    }
    if (hover?.key===key && hover.slot===slot && hover.outline?.isConnected) return;
    clearHover();
    const outline=element('div','pdf-canvas-hover');
    outline.setAttribute('aria-hidden','true');
    if (annotationRect) {
      outline.dataset.pdfHover=annotation?.subtype==='Widget' ? 'field' : 'annotation';
      placeOnPaper(outline,slot,annotationRect);
    } else if(graphic) {
      outline.dataset.pdfHover=graphic.kind;
      placeGraphicBounds(outline,slot,graphic.bounds);
    } else return;
    slot.surface.append(outline);
    slot.stage.dataset.pdfHoverCursor=graphic?.kind==='image' ? 'move' : 'pointer';
    hover={key,slot,outline};
  }
  if (options.editing) {
    viewport.addEventListener('pointermove',event=>{
      if (event.buttons) return;
      hoverPoint=event;
      hoverFrame ??= requestAnimationFrame(paintHover);
    },{passive:true,signal});
    viewport.addEventListener('pointerdown',()=>{
      if (hoverFrame!==undefined) cancelAnimationFrame(hoverFrame);
      hoverFrame=undefined;
    },{capture:true,signal});
    viewport.addEventListener('pointerup',clearHover,{capture:true,signal});
    viewport.addEventListener('pointerleave',event=>{ if (!event.buttons) { clearHover(); commentPopups.hover() } },{signal});
    viewport.addEventListener('pointercancel',clearHover,{signal});
    viewport.addEventListener('scroll',clearHover,{passive:true,signal});
    window.addEventListener('blur',clearHover,{signal});
    signal.addEventListener('abort',clearHover,{once:true});
  }
  if (options.editing) viewport.addEventListener('mousedown',event=>{
    const stage=event.target instanceof Element ? event.target.closest('.pdf-stage') : undefined;
    if (event.button!==2 || !editingText() || !stage || !(event.target instanceof Element) || event.target.closest(separateControl)) return;
    const selection=window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed) return;
    const range=selection.getRangeAt(0);
    if (!stage.contains(range.startContainer) || !stage.contains(range.endContainer)) return;
    if (Array.from(range.getClientRects()).some(rect=>event.clientX>=rect.left && event.clientX<=rect.right
      && event.clientY>=rect.top && event.clientY<=rect.bottom)) event.preventDefault();
  },{capture:true,signal});
  if (options.editing) viewport.addEventListener('pointerdown', event => {
    if (imageCrop || event.button !== 0 || !(event.target instanceof HTMLElement) || event.target.closest(separateControl)) return;
    const stage = event.target.closest<HTMLElement>('.pdf-stage');
    if (stage) {
      const slot=slots[Number(stage.dataset.page)-1];
      const onText=editingText() && (event.target.closest('[data-office-pdf-text]') || slot && glyphAt(slot,pointOnPage(slot,event.clientX,event.clientY)));
      pointer = { stage, id: event.pointerId, x: event.clientX, y: event.clientY, onText: Boolean(onText) };
    }
  }, { signal });
  if (options.editing) viewport.addEventListener('pointerup', event => {
    if (imageCrop || !(event.target instanceof HTMLElement)) return;
    const stage = event.target.closest<HTMLElement>('.pdf-stage') ?? (event.target === viewport
      ? textStageAt(event.clientX, event.clientY) : undefined);
    const hitPage = slots[Number(stage?.dataset.page) - 1];
    const start = pointer?.stage === stage && pointer?.id === event.pointerId ? pointer : undefined;
    pointer = undefined;
    if (!hitPage || event.target.closest(separateControl)) return;
    const slot=hitPage;
    vectorEdit?.abort();
    const tool = activeTool();
    const allowText = !['form','fill','link'].includes(tool);
    const allowGraphics = tool === 'content' && !textOnly() || tool === 'general';
    const point = pointOnPage(slot, event.clientX, event.clientY);
    const chosen = window.getSelection();
    const dragged = start && Math.hypot(start.x - event.clientX, start.y - event.clientY) >= textDragThreshold();
    const selection = allowText && chosen && !chosen.isCollapsed && chosen.rangeCount && stage?.contains(chosen.anchorNode)
      && stage.contains(chosen.focusNode) ? chosen.getRangeAt(0) : undefined;
    const inSelection = selection && event.button === 2 && [...selection.getClientRects()].some(rect =>
      event.clientX >= rect.left && event.clientX <= rect.right && event.clientY >= rect.top && event.clientY <= rect.bottom);
    const textRange = !start || dragged || inSelection ? selection : undefined;
    function nativePoint(node: Node | null, offset: number) {
      const span=node instanceof Text && node.parentElement?.closest<HTMLElement>('[data-office-pdf-text]');
      const item=span && textTargets.get(span);
      return item ? {item,offset} : undefined;
    }
    const anchor=textRange && chosen ? nativePoint(chosen.anchorNode,chosen.anchorOffset) : undefined;
    const focus=textRange && chosen ? nativePoint(chosen.focusNode,chosen.focusOffset) : undefined;
    const targetSpan = event.target.closest<HTMLElement>('[data-office-pdf-text]');
    const precise = !textRange ? glyphAt(slot,point) : undefined;
    const rangeSpan = textRange && textRange.startContainer === textRange.endContainer
      ? textRange.startContainer.parentElement?.closest<HTMLElement>('[data-office-pdf-text]') : undefined;
    const content = list(slot.snapshot?.pages)[0];
    const hitAnnotation = !textRange && !(start && !start.onText && Math.hypot(start.x - event.clientX, start.y - event.clientY) >= 4)
      ? annotationAtPoint(content, point, tool) : undefined;
    // A slanted strip is a direct target between glyphs too. Do not claim
    // clear pixels over a selectable image or a vector behind the text.
    const blockId=targetSpan && !precise && !textRange && tool==='content' && textTargets.get(targetSpan)?.textBlockId;
    const slanted=blockId && value(list(content?.textBlocks).find(item=>item.id===blockId)?.rotation)%90!==0;
    const contours=blockId && targetSpan ? glyphTargets.get(targetSpan) : undefined;
    const local=contours && glyphPoint(slot,point);
    const extendBlock=blockId && (event.metaKey || event.ctrlKey || slanted)
      && !(contours && local && pdfInGlyphBounds(contours,local.x,local.y))
      && !imageAtPoint(slot,content,point) && !graphicAboveImage(slot,content,point,undefined);
    const span = allowText && !hitAnnotation
      ? rangeSpan ?? precise ?? (targetSpan && (textRange || extendBlock || !glyphTargets.get(targetSpan)) ? targetSpan : undefined) : undefined;
    const withinRun = textRange && span?.firstChild && textRange.startContainer === span.firstChild && textRange.endContainer === span.firstChild
      ? { start: textRange.startOffset, end: textRange.endOffset } : undefined;
    const textStyleRanges=textRange && editingText() && !withinRun ? Array.from(slot.stage.querySelectorAll<HTMLElement>('[data-office-pdf-text]'))
      .flatMap(node=>{
        const leaf=node.firstChild;
        const text=textTargets.get(node);
        if (!(leaf instanceof Text) || !text || !textRange.intersectsNode(leaf)) return [];
        const start=textRange.startContainer===leaf ? textRange.startOffset : 0;
        const end=textRange.endContainer===leaf ? textRange.endOffset : leaf.length;
        return end>start ? [{text,start,end}] : [];
      }) : undefined;
    const range = textRange?.getBoundingClientRect() ?? span?.getBoundingClientRect();
    const area = start && !start.onText && Math.abs(start.x - event.clientX) > 3 && Math.abs(start.y - event.clientY) > 3;
    const a = area ? pointOnPage(slot, start.x, start.y) : range && pointOnPage(slot, range.left, range.top);
    const b = area ? point : range && pointOnPage(slot, range.right, range.bottom);
    const box = a && b ? { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(a.x - b.x), height: Math.abs(a.y - b.y) } : undefined;
    const suggestion=textRange && tool==='annotation' ? selectionMarkup(textRange,'StrikeOut') : [];
    const quadPoints = area && start ? pointsOfRect(Math.min(start.x, event.clientX), Math.min(start.y, event.clientY), Math.max(start.x, event.clientX), Math.max(start.y, event.clientY))
      : (textRange ? [...textRange.getClientRects()] : range ? [range] : []).filter(rect => rect.width > .25 && rect.height > .25)
        .flatMap(rect => pointsOfRect(rect.left, rect.top, rect.right, rect.bottom));
    function pointsOfRect(left: number, top: number, right: number, bottom: number) {
      const corners:[number,number][]=[[left, top], [right, top], [left, bottom], [right, bottom]];
      return corners.flatMap(([x, y]) => {
        const point = pointOnPage(slot, x, y); return [point.x, point.y];
      });
    }
    let image = span || hitAnnotation || !allowGraphics ? undefined : imageAtPoint(slot,content,point);
    const isWidget=hitAnnotation?.subtype==='Widget';
    const pickedWidget = isWidget ? indexedWidgets.get(stringValue(hitAnnotation?.id)) : undefined;
    const fields=tool==='form' && event.button===0
      ? selectedFieldWidgets(slot,content,isWidget ? hitAnnotation : undefined, area ? box : undefined,event.metaKey || event.ctrlKey) : undefined;
    const primaryField=fields?.at(-1) ?? (!fields?.length && pickedWidget
      && (tool!=='form' || !event.metaKey && !event.ctrlKey) && hitAnnotation ? {field:pickedWidget.field,widget:hitAnnotation} : undefined);
    const annotation = hitAnnotation?.subtype === 'Widget' ? undefined : hitAnnotation;
    const batch=tool==='annotation' && event.button===0 ? options.annotationBatch?.() : undefined;
    if (batch) {
      const extend=event.ctrlKey || event.metaKey;
      if (!extend) batch.clear();
      const candidates=area && box ? list(content?.annotations).filter(item=>{
        const rect=item.rect;
        return isBox(rect) && rect[0]>=box.x && rect[2]<=box.x+box.width
          && rect[1]>=box.y && rect[3]<=box.y+box.height;
      }) : extend && annotation ? [annotation] : [];
      for (const item of candidates) {
        if (!editableBatchAnnotation(item)) continue;
        const id=stringValue(item.id);
        if (extend && batch.has(id)) batch.delete(id);
        else batch.add(id);
      }
    }
    let path:Fields|undefined;
    let form:Fields|undefined;
    const graphic = allowGraphics && !span && !area && !hitAnnotation ? graphicAboveImage(slot,content,point,image) : undefined;
    if (graphic) {
      if (graphic.formName) form=graphic; else path=graphic;
      image=undefined;
    }
    const available=selectableGraphics(slot,content);
    const overlay=area && a && b ? [onPaper(slot,a.x,a.y),onPaper(slot,b.x,b.y)] as const : undefined;
    const region:PdfPickBox|undefined=overlay ? [
      Math.min(overlay[0].x,overlay[1].x)*slot.width, (1-Math.max(overlay[0].y,overlay[1].y))*slot.height,
      Math.max(overlay[0].x,overlay[1].x)*slot.width, (1-Math.min(overlay[0].y,overlay[1].y))*slot.height,
    ] : undefined;
    const textGroup=tool==='content' && event.button===0 && (event.metaKey || event.ctrlKey) && !hitAnnotation
      && (span && !textRange || area && box)
      ? extendedTextBlocks(slot,content,span ? textTargets.get(span) : undefined,area ? box : undefined) : undefined;
    const groupFocus=textGroup?.at(-1);
    const selectedRun=textGroup ? groupFocus && list(content?.textItems).find(item=>item.textBlockId===groupFocus.id)
      : span && !area && !isWidget ? textTargets.get(span) : undefined;
    const activeBlock=tool==='content' && !textRange && !textGroup ? textBlockForRun(slot,selectedRun)?.block : undefined;
    const selectedBlocks=textGroup ?? (activeBlock && activeBlock.canMove===true ? [activeBlock] : undefined);
    const objectKey=pdfObjectKey('path',path) ?? pdfObjectKey('form',form) ?? pdfObjectKey('image',image);
    const selected=available.find(item=>item.key===objectKey);
    const candidates=textGroup ? [] : region && allowGraphics ? containingPdfObjects(available,region) : selected ? [selected] : [];
    const toggled=!span && !hitAnnotation && (event.metaKey || event.ctrlKey);
    const objects=textGroup ? [] : updatePdfObjectSelection(activeGraphics(slot),expandGroups(available,candidates),toggled);
    if (objects.length || textGroup?.length || fields?.length || annotation?.subtype==='FreeText'
      || (tool==='annotation' && annotation?.subtype==='Square')) viewport.focus({preventScroll:true});
    if (objects.length || toggled && selected) {
      const first=objects.length===1 ? objects[0] : undefined;
      path=first?.kind==='path' ? first.value : undefined;
      form=first?.kind==='form' ? first.value : undefined;
      image=first?.kind==='image' ? first.value : undefined;
    }
    current = slot.number;
    options.select(current);
    controls();
    paintGraphicSelection(slot,objects);
    viewport.querySelector('.office-active-object')?.classList.remove('office-active-object');
    span?.classList.add('office-active-object');
    if(!inlineText?.hasEdit() && !dragged && !textRange && editingText() && span?.hasAttribute('data-pdf-inline-text-target') && event.button===0) {
      span.focus({preventScroll:true});
    }
    viewport.querySelector('.pdf-area-selection')?.remove();
    viewport.querySelector('.pdf-selected-annotation')?.remove();
    clearAnnotationFrame();
    if (primaryField) highlightAnnotation(slot,primaryField.widget);
    else if (annotation) highlightAnnotation(slot,annotation);
    if (tool==='annotation' && annotation && event.button===0 && !dragged && !event.metaKey && !event.ctrlKey) {
      commentPopups.toggle(slot.stage,stringValue(annotation.id));
    }
    paintSelectedFieldWidgets(slot,fields);
    if (batch) for (const page of visible) paintAnnotationBatch(page);
    highlightImage(slot,area || isWidget || annotation ? undefined : image);
    if (stage && area) {
      const bounds = stage.getBoundingClientRect();
      const outline = element('div', 'pdf-area-selection');
      outline.style.left = Math.min(start.x, event.clientX) - bounds.left + 'px';
      outline.style.top = Math.min(start.y, event.clientY) - bounds.top + 'px';
      outline.style.width = Math.abs(start.x - event.clientX) + 'px';
      outline.style.height = Math.abs(start.y - event.clientY) + 'px';
      stage.append(outline);
    }
    const bounds = hitAnnotation?.rect;
    const selectedBox = isBox(bounds) ? { x: bounds[0], y: bounds[1], width: bounds[2] - bounds[0], height: bounds[3] - bounds[1] }
      : box && box.width > 0 && box.height > 0 ? box : undefined;
    options.picked?.({ page: current, point, ...optionalField('box', selectedBox), objects,
      ...(suggestion.length===1 && suggestion[0]?.pageNumber===slot.number ? {suggestionQuads:suggestion[0].quadPoints} : {}),
      ...(quadPoints.length ? { quadPoints, selectedArea: Boolean(area), selectedText: !area && Boolean(textRange) } : {}),
      ...optionalField('textRange', withinRun), ...(anchor && focus && !area ? {nativeTextRange:{anchor,focus}} : {}),
      ...optionalField('text', selectedRun ?? textStyleRanges?.[0]?.text),...optionalField('textStyleRanges', textStyleRanges),...optionalField('textBlocks', selectedBlocks),
      ...optionalField('image', area || isWidget || textGroup ? undefined : image),...(path !== undefined && { path }),...(form !== undefined && { form }),...(annotation !== undefined && { annotation }),...optionalField('fieldWidgets', fields),
      ...(primaryField && { field: { ...primaryField.field, widget:primaryField.widget } }) });
    highlightTextBlock(slot,!textRange && editingText() ? selectedRun : undefined,textGroup);
  }, { signal });

  let thumbnailObserver: IntersectionObserver | undefined;
  const thumbnailQueue = new Map<HTMLElement, Page>();
  let activeThumbnail:{tile:HTMLElement;controller:AbortController}|undefined;
  function pumpThumbnails(): void {
    if (activeThumbnail || signal.aborted) return;
    const next = thumbnailQueue.entries().next().value;
    if (!next) return;
    const [tile, slot] = next;
    thumbnailQueue.delete(tile);
    const controller=new AbortController();
    const lifetime=AbortSignal.any([signal,controller.signal]);
    activeThumbnail={tile,controller};
    void raster(slot, Math.min(1, 150 / slot.width), lifetime, false).then(({ canvas }) => {
      lifetime.throwIfAborted();
      tile.replaceChildren(canvas);
      thumbnailObserver?.unobserve(tile);
    }).catch(() => { if(!lifetime.aborted)thumbnailObserver?.unobserve(tile) }).finally(() => { activeThumbnail = undefined; pumpThumbnails() });
  }
  function thumbnails(): void {
    const navigation = options.navigation;
    if (!navigation || thumbnailObserver || signal.aborted) return;
    const tiles = new Map<HTMLElement, Page>();
    thumbnailObserver = new IntersectionObserver(entries => {
      for (const entry of entries) {
        const tile = entry.target;
        if(!(tile instanceof HTMLElement))continue;
        const page=tiles.get(tile);
        if(page===undefined)continue;
        if (entry.isIntersecting) thumbnailQueue.set(tile, page);
        else {
          thumbnailQueue.delete(tile);
          if(activeThumbnail?.tile===tile)activeThumbnail.controller.abort();
        }
      }
      pumpThumbnails();
    });
    for (const slot of slots) {
      const tile = element('div', 'office-pdf-thumbnail');
      tile.style.aspectRatio = slot.width + ' / ' + slot.height;
      const physical=String(slot.number), logical=labels.get(slot.number);
      const alternate=logical && logical!==physical ? logical : undefined;
      const thumb = navigationItem(app.tr('page')+' '+physical+(alternate ? ' · '+alternate : ''),physical,event => {
        if (!options.selectThumbnail?.(slot.number, event)) jump(slot.number);
      }, tile);
      if (alternate) thumb.querySelector('.office-nav-index')?.append(element('small','pdf-thumbnail-page-label',alternate));
      thumb.dataset.officePdfPage = String(slot.number);
      navigation.append(thumb);
      tiles.set(tile, slot);
      thumbnailObserver.observe(tile);
    }
    controls();
  }
  function pump(): void {
    if (!mounted || signal.aborted) return;
    const ratio=window.devicePixelRatio;
    // Resize and intersection callbacks may produce a complete new raster
    // between two density polls. Compare against the last render request.
    displayDensity=ratio;
    while (queue < 2) {
      const target = [...visible].filter(page => !page.render && (page.drawn !== rasterScale(page) || page.drawnRatio !== ratio))
        .sort((left, right) => Math.abs(left.number - current) - Math.abs(right.number - current))[0];
      if (!target) return;
      const controller = new AbortController();
      const scale = rasterScale(target);
      target.render = controller;
      const loading = target.surface.querySelector('canvas.pdf-page') ? undefined : element('div','pdf-page-loading',
        local(['正在加载第 '+target.number+' 页','Loading page '+target.number]));
      if (loading) {
        loading.setAttribute('role','status');
        target.stage.setAttribute('aria-busy','true');
        target.stage.append(loading);
      }
      queue++;
      void draw(target, scale, ratio, controller.signal).catch(() => {
        if (controller.signal.aborted) return;
        const problem = element('div', 'pdf-page-error muted');
        const retry = button(app.tr('retryDocumentPage'), () => {
          retry.disabled = true;
          delete target.snapshot;
          delete target.drawn;
          pump();
        });
        delete target.snapshot;
        problem.append(element('span','',local(['第 '+target.number+' 页','Page '+target.number])+' · '+app.tr('pdfPageUnavailable')),retry);
        target.tiles?.dispose();
        delete target.tiles;
        target.surface.replaceChildren(problem);
      }).finally(() => {
        loading?.remove();
        if (loading) target.stage.removeAttribute('aria-busy');
        if (!controller.signal.aborted && scale===rasterScale(target) && ratio===window.devicePixelRatio) {
          target.drawn = scale;
          target.drawnRatio = ratio;
        }
        delete target.render;
        queue--;
        pump();
      });
    }
  }
  function releasePage(page: Page): void {
    visible.delete(page);
    clearPageSearch(page);
    commentPopups.remove(page.stage);
    if (page.stage.querySelector('.pdf-signature-placement-actions')) closeSignatureAppearance?.();
    if (page.surface.querySelector('.pdf-vector-edit')) vectorEdit?.abort();
    if (inlineText?.owns(page.surface)) return;
    if (page.surface.querySelector('.pdf-text-block-transform')) clearTextBlockFrame();
    if (page.surface.querySelector('.pdf-image-transform')) clearImageFrame();
    if (page.surface.querySelector('.pdf-widget-transform,.pdf-annotation-transform')) clearAnnotationFrame();
    page.render?.abort();
    page.tiles?.dispose();
    delete page.tiles;
    delete page.drawn;
    const layer = page.surface.querySelector('.pdf-text');
    const selection = window.getSelection();
    if (!page.stage.hidden && layer && (textDrag?.stage === page.stage
      || selection?.rangeCount && !selection.isCollapsed && selection.getRangeAt(0).intersectsNode(layer))) {
      retainedTextPages.add(page);
      page.surface.querySelector('.pdf-page')?.remove();
      return;
    }
    retainedTextPages.delete(page);
    delete page.snapshot;
    page.surface.replaceChildren();
  }
  const retainedTextPages = new Set<Page>();
  const verticalSelections = new Set<SVGSVGElement>();
  let verticalHover: HTMLElement | undefined;
  if (!options.editing) {
    viewport.addEventListener('pointermove',event=>{
      const target=event.target instanceof Element ? event.target : undefined;
      const stage=target?.closest<HTMLElement>('.pdf-stage');
      const next=stage && target?.closest('.pdf-text') && !target.closest('.pdf-text span')
        && verticalTextPoint(stage,event.clientX,event.clientY) ? stage : undefined;
      if (verticalHover===next) return;
      verticalHover?.removeAttribute('data-pdf-vertical-caret');
      verticalHover=next;
      verticalHover?.setAttribute('data-pdf-vertical-caret','');
    },{signal,passive:true});
    viewport.addEventListener('pointerleave',()=>{
      verticalHover?.removeAttribute('data-pdf-vertical-caret');
      verticalHover=undefined;
    },{signal});
  }
  window.document.addEventListener('selectionchange', () => {
    for (const overlay of verticalSelections) overlay.remove();
    verticalSelections.clear();
    const range=!options.editing ? readerSelection() : undefined;
    if (range) for (const slot of visible) {
      if (!slot.stage.hasAttribute('data-pdf-vertical-page')) continue;
      const namespace='http://www.w3.org/2000/svg';
      let overlay: SVGSVGElement | undefined;
      for (const span of slot.surface.querySelectorAll<HTMLElement>('[data-pdf-vertical-text]')) {
        if (!range.intersectsNode(span)) continue;
        const node=span.firstChild;
        const first=range.startContainer===node ? range.startOffset : 0;
        const last=range.endContainer===node ? range.endOffset : span.textContent.length;
        for (const glyph of verticalText.get(span) ?? []) {
          if (glyph.end<=first || glyph.start>=last) continue;
          if (!overlay) {
            overlay=document.createElementNS(namespace,'svg');
            overlay.classList.add('pdf-vertical-selection');
            overlay.setAttribute('viewBox','0 0 '+slot.width+' '+slot.height);
            overlay.setAttribute('preserveAspectRatio','none');
            overlay.setAttribute('aria-hidden','true');
          }
          const shape=document.createElementNS(namespace,'polygon');
          shape.setAttribute('points',[0,2,4,6].map(index=>glyph.points[index]+','+(slot.height-itemAt(glyph.points, index+1))).join(' '));
          overlay.append(shape);
        }
      }
      if (overlay) {
        slot.surface.append(overlay);
        verticalSelections.add(overlay);
      }
    }
    for (const page of retainedTextPages) {
      if (visible.has(page)) retainedTextPages.delete(page);
      else releasePage(page);
    }
  }, { signal });
  const byStage = new Map<Element, Page>(slots.map(page => [page.stage, page]));
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      const page = byStage.get(entry.target);
      if(!page)continue;
      if (!page.stage.hidden && (paged() || entry.isIntersecting)) visible.add(page);
      else releasePage(page);
    }
    pump();
  }, { root: viewport, rootMargin: '300px 0px' });
  // Fitting the page can change the viewport's scrollbar and its observed size.
  let resizeFrame: number | undefined;
  const resizeObserver = new ResizeObserver(() => {
    if (!mounted || presenting || resizeFrame !== undefined) return;
    resizeFrame = requestAnimationFrame(() => {
      resizeFrame = undefined;
      if (mounted && !presenting && !signal.aborted && viewport.isConnected) resize();
    });
  });
  let densityMedia:MediaQueryList;
  function watchDensity() {
    densityMedia=window.matchMedia('(resolution: '+window.devicePixelRatio+'dppx)');
    densityMedia.addEventListener('change',watchDensity,{once:true});
    if (mounted && viewport.isConnected && viewport.clientWidth) pump();
  }
  watchDensity();
  const resolutionTimer=window.setInterval(()=>{
    if (displayDensity!==window.devicePixelRatio && mounted && viewport.isConnected && viewport.clientWidth) pump();
  },250);
  const placementObserver = new MutationObserver(records => {
    if (!mounted || presenting || !viewport.isConnected) return;
    if (records.some(record => Array.from(record.addedNodes).some(node => node.contains(viewport)))) resize();
  });
  signal.addEventListener('abort', () => {
    clearHeldNativeSelection();
    for (const overlay of verticalSelections) overlay.remove();
    verticalHover?.removeAttribute('data-pdf-vertical-caret');
    cancelAnimationFrame(frame);
    cancelAnimationFrame(scrollFrame);
    observer.disconnect();
    viewport.removeAttribute('data-pdf-pan');
    viewport.removeAttribute('data-pdf-panning');
    viewport.removeAttribute('data-pdf-highlight-fields');
    resizeObserver.disconnect();
    if (resizeFrame !== undefined) cancelAnimationFrame(resizeFrame);
    window.clearInterval(resolutionTimer);
    densityMedia.removeEventListener('change',watchDensity);
    placementObserver.disconnect();
    thumbnailObserver?.disconnect();
    for (const slot of searchPaint.keys()) clearPageSearch(slot);
    for (const page of visible) {
      page.render?.abort();
      page.tiles?.dispose();
    }
  }, { once: true });
  viewport.addEventListener('scroll', moved, { signal, passive: true });
  document.addEventListener('visibilitychange', syncPlayback, { signal });
  bindPageKeys(viewport, () => current, slots.length, jumpWithHistory, signal, turn);
  const panTool=button(local(['手型工具','Hand tool']),()=>{
    if (!viewport.hasAttribute('data-pdf-pan')) hand.click();
  },'hand');
  const pointerTool=button(local(['选择工具','Selection tool']),()=>{
    drawAnnotation.cancel();clearMarkup();
    if(viewport.hasAttribute('data-pdf-pan')) hand.click();
    restoreFocus();
  },'mouse-pointer-2');
  const printTool=button(app.tr('printPreview'),()=>options.print?.(),'printer');
  printTool.disabled=object(snapshot.pdfAccess).print===false;
  const typing=button(local(['键入即编辑','Type to edit']),()=>{
    typeToEdit=!typeToEdit;
    localStorage.setItem(typeKey,String(typeToEdit));refreshContext();restoreFocus();
  });
  const boundary=button(local(['文字边界','Text boundaries']),()=>{
    fieldTools.querySelector<HTMLButtonElement>('[data-pdf-boundaries]')?.click();
    restoreFocus();
  });
  const formHint=button(local(['高亮表单域','Highlight form fields']),()=>{
    highlighter.click();
    refreshContext();
  });
  const exit=button(local(['退出工具','Exit tool']),()=>{
    if (imageCrop) { imageCrop.close();return }
    if (viewport.hasAttribute('data-pdf-drawing')) { drawAnnotation.cancel();return }
    if (markup) { clearMarkup();return }
    if(freeText?.owns()) { freeText.cancel();refreshContext();return }
    clearTextBlockFrame();
    clearImageFrame();
    clearAnnotationFrame();
    options.exitTool?.();
  });
  function syncPointerTools():void {
    const pan=viewport.hasAttribute('data-pdf-pan');
    panTool.setAttribute('aria-pressed',String(pan));
    pointerTool.setAttribute('aria-pressed',String(!pan && !viewport.matches('[data-pdf-drawing],[data-pdf-markup]')));
  }
  function restoreFocus():void {
    const control=viewport.querySelector<HTMLElement>('.pdf-inline-text-input,.pdf-free-text-editor textarea,.pdf-free-text-draft')
      ?? viewport.querySelector<HTMLElement>('.pdf-image-rotate-handle,.pdf-image-transform-handle')
      ?? viewport.querySelector<HTMLElement>('.pdf-text .office-active-object');
    (control ?? viewport).focus({preventScroll:true});
  }
  const ocrPage=button(local(['本机识别当前页','Recognize page locally']),()=>options.offerOcr?.(false));
  const ocrArea=button(local(['框选本机识别','Select OCR region']),()=>options.offerOcr?.(true));
  function refreshContext():void {
    if(!context || signal.aborted) return;
    const tool=activeTool();
    const drawing=viewport.dataset.pdfDrawing;
    const selection=options.objectSelection?.();
    const focusId=options.formFocus?.get();
    const focus=tool==='fill' && focusId ? indexedWidgets.get(focusId) : undefined;
    context.update(tool,focus && value(focus.widget.pageNumber)===current ? {page:current,field:focus.field} : selection,drawing,!!imageCrop,
      drawingPlacement,viewport.hasAttribute('data-pdf-image-resize'));
    if(tool==='link' && selection?.annotation?.subtype==='Link'){
      const destination=object(selection.annotation.destination);
      const page=value(destination.pageNumber);
      const link=object(selection.annotation.action);
      context.summary.textContent=page ? local(['目标第 '+page+' 页 · 拖动边框调整热区','Target page '+page+' · Drag the frame to adjust'])
        : stringValue(link.uri || selection.annotation.contents) || local(['未解析的链接目标','Unresolved target']);
    }
    if(tool==='annotation' && (markup || drawing && ['ink','arrow','line','polygon','cloud'].includes(drawing)
      || drawing==='annotation-area' && ['Rectangle annotation','Ellipse annotation'].includes(drawingPlacement?.[1]??''))) {
      context.summary.textContent=local(options.continuousAnnotations?.()
        ? ['连续批注 · Esc 结束','Repeat annotations · Esc to stop']
        : ['单次批注 · Esc 取消','One annotation · Esc to cancel']);
    }
    syncPointerTools();
    const writing=!!inlineText?.hasEdit();
    const sheet=list(slots[current-1]?.snapshot?.pages)[0];
    const scanned=!!options.offerOcr && !writing && !drawing && !!sheet && (tool==='content'||tool==='general')
      && list(sheet.images).length>0 && !list(sheet.textItems).some(item=>stringValue(item.text).trim());
    ocrPage.hidden=ocrArea.hidden=!scanned;
    if(scanned)context.summary.textContent=local(['图片页 · 未检测到原生文字','Image page · no native text']);
    const textTools=inlineText && !scanned && editingText() && !options.objectSelection?.()?.image && !drawing;
    formHint.hidden=!canHighlight || (tool!=='fill' && tool!=='form') || !!drawing;
    formHint.setAttribute('aria-pressed',String(highlightFields));
    typing.hidden=!textTools || writing;
    boundary.hidden=!textTools || writing;
    typing.setAttribute('aria-pressed',String(typeToEdit));
    boundary.setAttribute('aria-pressed',String(viewport.hasAttribute('data-pdf-text-boundaries')));
    if(!writing) {
      if (exit.parentElement!==context.finish) context.finish.replaceChildren(exit);
      exit.hidden=tool==='general' && !drawing && !markup && !options.objectSelection?.()?.text && !options.objectSelection?.()?.image;
      exit.textContent=local(tool==='fill' ? ['完成填写','Finish filling'] : imageCrop ? ['退出裁剪','Exit crop'] : ['退出工具','Exit tool']);
      exit.setAttribute('aria-label',exit.textContent);
    }
  }
  if (context) {
    context.root.hidden=false;
    context.common.replaceChildren(panTool,pointerTool,printTool);
    context.settings.replaceChildren(typing,boundary,formHint,ocrPage,ocrArea);
    context.focusTarget(restoreFocus);
    refreshContext();
    const observe=new MutationObserver(refreshContext);
    observe.observe(viewport,{attributes:true,attributeFilter:['data-pdf-cropping-image','data-pdf-drawing','data-pdf-markup']});
    signal.addEventListener('abort',()=>{
      observe.disconnect();
      context.root.hidden=true;
      context.collapse();
      context.finish.replaceChildren();
      context.common.replaceChildren();
      context.settings.replaceChildren();
      context.focusTarget(()=>{});
    },{once:true});
  }
  arrangePages();
  viewport.append(pages);
  frame = requestAnimationFrame(() => {
    if (signal.aborted) return;
    mounted = true;
    const openTarget = pdfViewTarget(snapshot.openDestination);
    if (!options.restore && stored.page === undefined && slots[value(openTarget.pageNumber) - 1]) follow(openTarget, false);
    else resize(readingAnchor());
    resizeObserver.observe(viewport);
    placementObserver.observe(viewport.closest('#docks') ?? document.body, { childList: true, subtree: true });
    for (const slot of slots) observer.observe(slot.stage);
  });
  return {
    readingTarget():PdfReadTarget|undefined {
      const range=readerSelection();
      if(!range || range.startContainer!==range.endContainer)return;
      const span=range.startContainer.parentElement?.closest<HTMLElement>('[data-pdf-search-run]');
      if(!span)return;
      return {page:Number(span.closest<HTMLElement>('.pdf-stage')?.dataset.page),index:Number(span.dataset.pdfSearchRun),
        start:range.startOffset,end:range.endOffset,text:span.textContent??''};
    },
    editReadingTarget(target:PdfReadTarget):void {
      const slot=slots[target.page-1];
      if(!slot || signal.aborted)return;
      waitingForText=target;
      if(current!==slot.number) jump(slot.number);
      resumeText(slot);
    },
    showTextFormatPreview(page?:number,image?:string) {
      viewport.querySelector('.pdf-text-format-preview')?.remove();
      const slot=page===undefined ? undefined : slots[page-1];
      if (!slot || !image || signal.aborted || !editingText()) return;
      const preview=element('img','pdf-inline-page-preview pdf-text-format-preview');
      preview.alt='';
      preview.setAttribute('aria-hidden','true');
      preview.src='data:image/png;base64,'+image;
      slot.surface.prepend(preview);
    },
    jump,
    zoom,
    holdNativeTextSelection,
    restoreNativeTextSelection,
    focusFormWidget,
    locateObject,
    contextWidget(target:Element,x:number,y:number) {
      if (activeTool()!=='form' || viewport.hasAttribute('data-pdf-drawing')) return;
      const stage=target.closest<HTMLElement>('.pdf-stage');
      const slot=slots[Number(stage?.dataset.page)-1];
      if (!slot?.snapshot) return;
      const content=list(slot.snapshot.pages)[0];
      const widget=annotationAtPoint(content,pointOnPage(slot,x,y),'form');
      const indexed=widget && indexedWidgets.get(stringValue(widget.id));
      if (widget && indexed) {highlightAnnotation(slot,widget);return {page:slot.number,widget,field:indexed.field}}
      return undefined;
    },
    beginImageCrop(page:number,image:Fields,apply:(crop:PdfImageCrop,move?:PdfPlacement)=>Promise<void>):boolean {
      const slot=slots[page-1],key=pdfObjectKey('image',image);
      const bitmap=slot && key && slot.imagePreviews?.get(key);
      if (!slot || !bitmap || signal.aborted || activeTool()!=='content') return false;
      imageCrop?.close();
      clearImageFrame();
      clearHover();
      viewport.dataset.pdfCroppingImage='';
      imageCrop=mountPdfImageCrop({image,bitmap,surface:slot.surface,viewport,unit:value(slot.info.userUnit)||1,signal,
        toPaper:({x,y})=>({x:x/slot.width,y:1-y/slot.height}),
        fromScreen:(x,y)=>paperCoordinates(slot,pointOnPage(slot,x,y)),local,apply,
        finished:()=>{
          imageCrop=undefined;
          delete viewport.dataset.pdfCroppingImage;
          refreshContext();
          if (!signal.aborted && editingText() && options.objectSelection?.()?.image===image) {
            highlightImage(slot,image);viewport.focus({preventScroll:true});
          }
        },
      });
      if (imageCrop) { refreshContext();return true }
      delete viewport.dataset.pdfCroppingImage;
      highlightImage(slot,image);
      return false;
    },
    contextImage(target:Element,x:number,y:number) {
      if (imageCrop || !['content','general'].includes(activeTool()) || viewport.matches('[data-pdf-drawing],[data-pdf-pan]')) return;
      const stage=target.closest<HTMLElement>('.pdf-stage');
      const slot=slots[Number(stage?.dataset.page)-1];
      if (!slot || !slot.snapshot) return;
      const content=list(slot.snapshot.pages)[0];
      const point=pointOnPage(slot,x,y);
      if (glyphAt(slot,point) || annotationAtPoint(content,point)) return;
      const image=imageAtPoint(slot,content,point);
      if (image && !graphicAboveImage(slot,content,point,image)) return {page:slot.number,image};
      return undefined;
    },
    objects:(page:number)=>{const slot=slots[page-1];return slot ? selectableGraphics(slot) : []},
    objectKey:()=>{const slot=slots[current-1];return slot ? chosenObject(slot)?.key : undefined},
    updateObjectClipOutline,
    location,
    thumbnails,
    async pageSample(page:number, cancel:AbortSignal) {
      const slot=slots[page-1];
      if(!slot)return;
      return (await raster(slot, Math.min(1, 420 / slot.width), AbortSignal.any([signal,cancel]), false)).canvas;
    },
    refreshAnnotationBatch:()=>{ for (const page of visible) paintAnnotationBatch(page) },
    searchMatches: setSearchMatches,
    jumpToSearch(page:number) {
      if (page!==current) follow({pageNumber:page});
      else if (!visible.has(itemAt(slots, page-1))) jump(page);
    },
    searchRange(page:number) {
      const slot=slots[page-1];
      return slot && paintPageSearch(slot);
    },
    markupMode:()=>markup?.kind,
    drawingMode:()=>viewport.dataset.pdfDrawing,
    startInkEraser(strategy:'stroke'|'path',commit:(edits:Fields[])=>void) {
      if (activeTool()!=='annotation' || signal.aborted) return;
      cancelInkErasing?.();
      drawAnnotation.cancel();clearMarkup();clearHover();
      viewport.dataset.pdfDrawing=strategy==='path'?'ink-erase-path':'ink-erase-stroke';
      cancelInkErasing=mountPdfInkEraser(viewport,signal,strategy,event=>{
        const stage=event.target instanceof Element ? event.target.closest<HTMLElement>('.pdf-stage') : undefined;
        const slot=slots[Number(stage?.dataset.page)-1];
        if (!slot || !stage || !slot.snapshot) return;
        return {page:slot.number,stage,surface:slot.surface,coordinates:pointOnPage(slot,event.clientX,event.clientY),
          radius:10/Math.max(.05,slot.scale*(value(slot.info.userUnit)||1)),annotations:list(slot.snapshot.pages)[0]?.annotations,
          toPaper:point=>onPaper(slot,point.x,point.y)};
      },edits=>{
        if(edits.length)commit(edits);
        else app.alert(local(['未碰到可擦除的墨迹。正文与图片保持不变。','No editable ink hit. Text and pictures are unchanged.']));
      },()=>{cancelInkErasing=undefined;delete viewport.dataset.pdfDrawing;options.drawingChanged?.()});
      options.drawingChanged?.();
    },
    drawingPlacement:()=>drawingPlacement?.[1],
    stageSignatureAppearance,
    beginAnnotationBatch,
    vectorEdit:()=>({available:Boolean(selectedVector()),active:Boolean(vectorEdit)}),
    toggleVectorEdit,
    beginPagePlacement(mode:'fill-point'|'caret-point'|'widget-area'|'link-area'|'annotation-point'|'annotation-area'|'image-point', label:Caption, setup:(placement:PdfPagePlacement)=>void,
      preview?:PdfPointPlacementPreview,shape?:PdfShapePreview) {
      const tool=mode==='fill-point'?'fill':mode==='widget-area'?'form':mode==='link-area'?'link':mode==='image-point'?'content':'annotation';
      if (signal.aborted || activeTool()!==tool) return;
      closeSignatureAppearance?.();
      crop?.close();
      clearOcrRegion();
      if (viewport.hasAttribute('data-pdf-pan')) hand.click();
      function pointBox(slot:Page, point:{x:number;y:number},end?:{x:number;y:number}): PdfCropBox {
        const bounds=pageBox(slot);
        if (end && preview?.resizable) {
          return [Math.max(bounds[0],Math.min(point.x,end.x)),Math.max(bounds[1],Math.min(point.y,end.y)),
            Math.min(bounds[2],Math.max(point.x,end.x)),Math.min(bounds[3],Math.max(point.y,end.y))];
        }
        const initialWidth=preview?.width ?? (mode==='fill-point'?148:24),initialHeight=preview?.height ?? 24;
        const scale=mode==='image-point' ? Math.min(1,(bounds[2]-bounds[0])/initialWidth,(bounds[3]-bounds[1])/initialHeight) : 1;
        const width=initialWidth*scale,height=initialHeight*scale;
        const x=Math.max(bounds[0],Math.min(point.x,bounds[2]-width));
        const y=Math.max(bounds[1],Math.min(point.y-(mode==='image-point'?height:0),bounds[3]-height));
        return [x,y,Math.min(bounds[2],x+width),Math.min(bounds[3],y+height)];
      }
      drawAnnotation(mode==='caret-point'||mode==='fill-point'?'annotation-point':mode,({page,points})=>{
        const slot=slots[page-1];
        if (!slot) return;
        const first=points[0],last=points.at(-1);
        if(!first||!last)return;
        let snapped:PdfCropBox|undefined;
        if (mode==='caret-point') {
          const where=onPaper(slot,first.x,first.y);
          const point={x:where.x*slot.width,y:(1-where.y)*slot.height};
          let gap:ReturnType<typeof pdfInsertionGap>;
          for (const span of slot.stage.querySelectorAll<HTMLElement>('.pdf-text span:not([data-pdf-nonpainting-text])')) {
            const item=textTargets.get(span);
            const hit=item && pdfInsertionGap(item,point);
            if(hit && (!gap || hit.distance<gap.distance))gap=hit;
          }
          if(!gap) {app.alert(local(['请点击需要插入建议的字缝。','Choose an insertion point in text.']));return}
          const {x,y}=nativePaperPoint(slot,gap.x/slot.width,1-gap.y/slot.height);
          const size=Math.max(7,Math.min(19,gap.height*.76/(value(slot.info.userUnit)||1)));
          snapped=[x-size*.5,y-size*.78,x+size*.5,y+size*.22];
        }
        const widget=mode==='fill-point' ? annotationAtPoint(list(slot.snapshot?.pages)[0],first,'form') : undefined;
        if(widget && isBox(widget.rect))snapped=widget.rect;
        const box:PdfCropBox=snapped ? snapped : mode==='fill-point'||mode==='annotation-point' || mode==='image-point' ? pointBox(slot,first,points.length>1?last:undefined)
          : [Math.min(first.x,last.x),Math.min(first.y,last.y),Math.max(first.x,last.x),Math.max(first.y,last.y)];
        if (box[2]-box[0]<4 || box[3]-box[1]<4) {
          app.alert(local(['请拖出至少 4 × 4 个页面单位的区域。','Draw an area of at least 4 × 4 page units.']));
          return;
        }
        const draft=element('div',tool==='form'?'pdf-widget-placement':tool==='link'?'pdf-link-placement'
          : mode==='image-point'?'pdf-image-placement-target':'pdf-note-placement',local(label));
        const a=screenPoint(slot,box[0],box[1]),b=screenPoint(slot,box[2],box[3]);
        draft.style.left=Math.min(a.x,b.x)*100+'%';
        draft.style.top=Math.min(a.y,b.y)*100+'%';
        draft.style.width=Math.abs(a.x-b.x)*100+'%';
        draft.style.height=Math.abs(a.y-b.y)*100+'%';
        slot.stage.append(draft);
        setup({page,box,anchor:draft,signal,...(widget?{widgetId:stringValue(widget.id)}:{})});
      }, undefined, undefined, preview && {
        ...optionalField('resizable', preview.resizable),
        show:({page,point},origin)=>{
          const slot=slots[page-1];
          if (!slot) return;
          const box=pointBox(slot,origin??point,origin?point:undefined);
          if (mode==='image-point') {
            const center=onPaper(slot,(box[0]+box[2])/2,(box[1]+box[3])/2);
            const scale=(value(slot.info.userUnit)||1)/slot.width*100;
            Object.assign(preview.element.style,{
              left:center.x*100+'%',top:center.y*100+'%',
              width:(box[2]-box[0])*scale+'cqw',height:(box[3]-box[1])*scale+'cqw',
              transform:'translate(-50%,-50%) rotate('+value(slot.info.rotation)+'deg)',
            });
          } else placeOnPaper(preview.element,slot,box);
          if (preview.element.parentElement!==slot.surface) slot.surface.append(preview.element);
        },
        clear:()=>preview.element.remove(),
      },label,shape);
    },
    async beginTextMarkup(kind:PdfTextMarkup,apply:(edits:Fields[])=>void,changed:()=>void) {
      await inlineText?.commit();
      if (signal.aborted) return;
      drawAnnotation.cancel();
      crop?.close();
      const selection=window.getSelection();
      const range=selection?.rangeCount ? selection.getRangeAt(0) : undefined;
      if (range && !range.collapsed && viewport.contains(range.startContainer) && viewport.contains(range.endContainer)) {
        const edits=selectionMarkup(range,kind);
        if (edits.length) { selection?.removeAllRanges(); apply(edits); return }
      }
      const repeated=markup?.kind===kind;
      clearMarkup();
      if (repeated) return;
      if (viewport.hasAttribute('data-pdf-pan')) hand.click();
      markup={kind,apply,changed};
      viewport.dataset.pdfMarkup=kind;
      changed();
    },
    async commitTextEdit() {
      await inlineText?.commit();
      await freeText?.commit();
      if (focusedWidget?.control.isConnected && activeTool() === 'fill') await focusedWidget.commit();
    },
    commitBeforeToolChange(next:PdfCanvasTool): Promise<void|false>|undefined {
      const current=activeTool();
      if (next===current) return;
      if (next==='annotation' && inlineText?.hasEdit()) return inlineText.beforeComment();
      if (next!=='general' && next!=='content' && inlineText?.hasEdit()) return inlineText.commit();
      if (next!=='annotation' && freeText?.owns()) return freeText.commit();
      if (current==='fill' && focusedWidget?.control.isConnected) return focusedWidget.commit();
      return undefined;
    },
    openNewFreeText(placement:PdfPagePlacement):void {
      const slot=slots[placement.page-1];
      if (!slot || !freeText || !writeFreeText) { placement.anchor.remove(); return }
      const [x,y,right,top]=placement.box;
      void freeText.open({
        surface:slot.surface,locate:node=>placeOnPaper(node,slot,placement.box),
        fontSize:12*(value(slot.info.userUnit)||1)/slot.width*100,value:'',placed:placement.anchor,
        write:text=>writeFreeText({operation:'addFreeTextAnnotation',pageNumber:slot.number,x,y,width:right-x,height:top-y,text}),
      });
    },
    async beginTextPlacement() {
      if (viewport.dataset.pdfDrawing==='text-area') { drawAnnotation.cancel();return }
      if (!inlineText) return;
      await inlineText.commit();
      if (signal.aborted) return;
      if (viewport.hasAttribute('data-pdf-pan')) hand.click();
      drawAnnotation('text-area', ({ page, points }) => {
        const slot = slots[page - 1];
        const revision = object(slot?.snapshot?.astRevision);
        if (!slot || typeof revision.documentId !== 'string' || typeof revision.revision !== 'number') return;
        const first = points[0], last = points.at(-1);
        if(!first||!last)return;
        if(points.length===1) {
          const relative=screenPoint(slot,first.x,first.y);
          const rect=slot.stage.getBoundingClientRect();
          const x=rect.left+relative.x*rect.width,y=rect.top+relative.y*rect.height;
          const span=glyphAt(slot,first) ?? document.elementFromPoint(x,y)?.closest<HTMLElement>('[data-office-pdf-text]');
          if(span && slot.stage.contains(span)) {
            if(span.hasAttribute('data-pdf-inline-text-target')) {
              // The browser still dispatches a click after the placement pointerup.
              // Let it finish before giving the original run its insertion point.
              requestAnimationFrame(()=>{
                if(signal.aborted || !span.isConnected || !editingText())return;
                const target=textPoint(slot.stage,x,y,true);
                if(target?.node===span.firstChild)window.getSelection()?.collapse(target.node,target.offset);
                activateText?.(span);
              });
            }
            else app.alert(local(pdfNativeEditNotice(textTargets.get(span)) ?? ['无法直接修改此处原文。','This text cannot be edited inline.']));
            return;
          }
        }
        const bounds = pageBox(slot);
        const fontSize = 12;
        const x = Math.min(first.x, last.x);
        const y = Math.max(bounds[1] + 1, points.length > 1 ? Math.max(first.y, last.y) - fontSize : first.y);
        const width = Math.min(bounds[2] - x, Math.abs(last.x - first.x) || fontSize*1.3);
        if (width < 1) return;
        const boxHeight = points.length>1 ? Math.max(fontSize*1.04,Math.abs(last.y-first.y)) : undefined;
        void inlineText.open({ anchor:slot.surface, surface:slot.surface, pageNumber:page,pageWidth:slot.width,start:0,end:0,
          layout:(projected,text)=>{
            const block=projected.textBlocks.findLast(candidate=>candidate.text===text);
            if (!block) return;
            const runs=projected.textItems.filter(item=>item.textBlockId===block.id)
              .map(item=>({item,start:value(item.textBlockStart)}));
            if (runs.length) return {width:slot.width,height:slot.height,runs};
            return undefined;
          },
          addition: omitUndefined({ documentId:revision.documentId, revision:revision.revision, x, y, fontSize, boxWidth:points.length>1 ? width : undefined, boxHeight,
            topLeft:onPaper(slot,x,y+fontSize), topRight:onPaper(slot,x+width,y+fontSize),
            bottomLeft:onPaper(slot,x,y+fontSize-(boxHeight ?? fontSize)) }),
        });
      });
    },
    async beginPageCrop(selected: number[], apply: (edits:Fields[])=>Promise<void>) {
      await inlineText?.commit();
      if (signal.aborted) return;
      crop?.close();
      if (viewport.hasAttribute('data-pdf-pan')) hand.click();
      drawAnnotation('crop-area', ({ page, points }) => {
        const slot = slots[page-1];
        if (!slot) return;
        if (page !== current) jump(page);
        const first = points[0], last = points.at(-1);
        if(!first||!last)return;
        const bounds = pageBox(slot);
        viewport.setAttribute('data-pdf-cropping','');
        crop = { page, ...showPdfPageCrop({
          viewport,stage:slot.stage,bounds,initial:[Math.min(first.x,last.x),Math.min(first.y,last.y),Math.max(first.x,last.x),Math.max(first.y,last.y)],
          unit:value(slot.info.userUnit)||1,
          orientation:page=>value(slots[page-1]?.info.rotation),
          toView: point=>screenPoint(slot,point.x,point.y), fromView:(x,y)=>pointOnPage(slot,x,y), signal, local,
          pages: scope => scope==='current' ? [page] : scope==='selected' ? selected
            : slots.map(entry=>entry.number).filter(number=>scope==='all'||number%2===(scope==='odd'?1:0)),
          async apply(pageNumbers,box) {
            const width=bounds[2]-bounds[0], height=bounds[3]-bounds[1];
            const ratio:PdfCropBox=[(box[0]-bounds[0])/width,(box[1]-bounds[1])/height,(bounds[2]-box[2])/width,(bounds[3]-box[3])/height];
            const edits=pageNumbers.flatMap(pageNumber=>{
              const target=slots[pageNumber-1];
              if (!target) return [];
              const [left,bottom,right,top]=pageBox(target);
              const w=right-left,h=top-bottom;
              const result=[left+ratio[0]*w,bottom+ratio[1]*h,right-ratio[2]*w,top-ratio[3]*h];
              if (result[0]===left && result[1]===bottom && result[2]===right && result[3]===top) return [];
              return [{ operation:'setPageGeometry', pageNumber, cropBox:result }];
            });
            if(edits.length) await apply(edits);
          },
          closed:()=>{ crop=undefined; viewport.removeAttribute('data-pdf-cropping') },
        }) };
      });
    },
    refreshTool() {
      refreshContext();
      const tool = activeTool();
      const filtered=textOnly();
      if (viewport.dataset.pdfTool === tool && viewport.hasAttribute('data-pdf-text-only')===filtered) return;
      viewport.toggleAttribute('data-pdf-text-only',filtered);
      viewport.dataset.pdfTool = tool;
      cancelInkErasing?.();
      vectorEdit?.abort();
      if (tool!=='content'||filtered) {imageCrop?.close();closeSignatureAppearance?.()}
      clearHover();
      commentPopups.hover();
      commentPopups.refresh();
      if (tool!=='fill' && document.activeElement===focusedWidget?.control) viewport.focus({preventScroll:true});
      if (tool!=='annotation' && freeText?.owns()) void freeText.commit().catch((error: unknown) =>app.alert(error));
      crop?.close();
      clearMarkup();
      clearOcrRegion();
      finishTextDrag(true);
      drawAnnotation.cancel();
      if (!editingText() || filtered) {
        viewport.querySelector('.pdf-text-format-preview')?.remove();
        clearHeldNativeSelection();
        const selection=window.getSelection();
        if (selection?.anchorNode && viewport.contains(selection.anchorNode)) selection.removeAllRanges();
        clearTextBlockFrame();
        const page = slots[current - 1];
        if (page) highlightImage(page);
        viewport.querySelectorAll('.pdf-text .office-active-object').forEach(node => node.classList.remove('office-active-object'));
        viewport.querySelectorAll('.pdf-object-selection, .pdf-area-selection').forEach(node => node.remove());
      }
      clearAnnotationFrame();
      viewport.querySelectorAll('.pdf-group-widget').forEach(node=>node.remove());
      const selected = options.annotationSelection?.();
      updateObjectClipOutline();
      if (!selected || !annotationForTool(tool,selected.subtype)) viewport.querySelector('.pdf-selected-annotation')?.remove();
    },
    cancelTextEdit: () => { inlineText?.cancel(); freeText?.cancel() },
    hasTextEdit: () => inlineText?.hasEdit() === true || freeText?.owns() === true,
    canRefreshWidget: (active: Element) => focusedWidget?.control === active && !focusedWidget.hasDraft(),
    drawAnnotation,
    showAnnotation,
    showOcrRegion, clearOcrRegion,
    selectPageRegion:(purpose:'capture'|'erase',
      pick:(page:number,crop:number[],turn:number,box:{x:number;y:number;width:number;height:number})=>void)=>{
      if(!options.capturePage)return;
      if(viewport.dataset.pdfDrawing==='capture-area'){drawAnnotation.cancel();return}
      const pan=viewport.hasAttribute('data-pdf-pan')&&!temporaryHand;
      if(viewport.hasAttribute('data-pdf-pan'))setHand(false);
      const focus=document.activeElement;
      const selection=window.getSelection();
      const saved=selection?.rangeCount && viewport.contains(selection.anchorNode)
        ? selection.getRangeAt(0).cloneRange() : undefined;
      drawAnnotation('capture-area',({page,points})=>{
        const slot=slots[page-1],first=points[0],last=points.at(-1);
        if(!slot||!first||!last)return;
        // Crop in the page's own unturned raster. The display quarter turn
        // is applied by the output renderer only after the crop.
        const a=onPaper(slot,first.x,first.y),b=onPaper(slot,last.x,last.y);
        const crop=[Math.min(a.x,b.x)*slot.width,Math.min(a.y,b.y)*slot.height,
          (1-Math.max(a.x,b.x))*slot.width,(1-Math.max(a.y,b.y))*slot.height];
        pick(page,crop.map(n=>Math.max(0,n)),viewRotation,{
          x:Math.min(first.x,last.x),y:Math.min(first.y,last.y),
          width:Math.abs(first.x-last.x),height:Math.abs(first.y-last.y),
        });
      },undefined,()=>{
        if(signal.aborted)return;
        if(pan)setHand(true);
        if(focus instanceof HTMLElement && focus.isConnected)focus.focus({preventScroll:true});
        if(selection && saved && saved.startContainer.isConnected && saved.endContainer.isConnected) {
          selection.removeAllRanges();
          selection.addRange(saved);
        }
      },undefined,purpose==='erase' ? ['框选可见覆盖区域','Draw a visible cover rectangle']
        : ['框选页面截图','Draw a page capture rectangle']);
    },
    selectOcrRegion:(pick:(page:number,bounds:PdfPickBox)=>void,ended?:()=>void)=>{
      if(viewport.hasAttribute('data-pdf-pan'))setHand(false);
      clearOcrRegion();
      window.getSelection()?.removeAllRanges();
      drawAnnotation('ocr-area',({page,points})=>{
        const slot=slots[page-1],a=points[0],b=points.at(-1);
        if(!slot || !a || !b)return;
        const from=onPaper(slot,a.x,a.y),to=onPaper(slot,b.x,b.y);
        const bounds:[number,number,number,number]=[Math.min(from.x,to.x)*slot.width,(1-Math.max(from.y,to.y))*slot.height,
          Math.max(from.x,to.x)*slot.width,(1-Math.min(from.y,to.y))*slot.height];
        ocrRegion={page,bounds};
        paintOcrRegion(slot,bounds);
        pick(page,bounds);
      },undefined,ended,undefined,['框选识别范围','Draw OCR region']);
    },
    openView: () => ({ pageNumber: current, zoom: zoomPercent() / 100 }),
    // Derive the quotation from visible glyph centres. Do not copy document text
    // into annotation Contents or the file's revision history just to show a card.
    markupExcerpt(annotation:Fields):string|undefined {
      const slot=slots[value(annotation.pageNumber)-1];
      const points=annotation.quadPoints;
      if(!slot || object(snapshot.pdfAccess).copy===false || !numbers(points) || !points.length || points.length%8!==0)return;
      const boxes: { a: number; b: number; ax: number; ay: number; bx: number; by: number; det: number; }[]=[];
      for(let i=0;i<points.length;i+=8) {
        const coords=points.slice(i,i+8);
        if(!isQuad(coords))continue;
        const [a,b,c,d,e,f]=coords;
        const ax=c-a,ay=d-b,bx=e-a,by=f-b;
        const det=ax*by-ay*bx;
        if(Math.abs(det)>.0001)boxes.push({a,b,ax,ay,bx,by,det});
      }
      const excerpts: string[]=[];
      for(const item of list(list(slot.snapshot?.pages)[0]?.textItems)){
        const text=stringValue(item.text);
        const quad=pdfTextMarkupQuad(item,0,text.length);
        if(!quad || !isGlyphRun(item.advances) || item.paintsVisibleInk===false)continue;
        const width=item.advances.reduce((sum,[,advance])=>sum+advance,0);
        if(!(width>0))continue;
        let x=0,segment='';
        for(const [char,advance] of item.advances) {
          const t=(x+advance/2)/width;
          x+=advance;
          const mid=(i:0|1,j:2|3)=>({x:(quad[i].x+quad[j].x)/2,y:(quad[i].y+quad[j].y)/2});
          const from=mid(0,2),to=mid(1,3);
          const p=nativePaperPoint(slot,(from.x+(to.x-from.x)*t)/slot.width,1-(from.y+(to.y-from.y)*t)/slot.height);
          if(boxes.some(({a,b,ax,ay,bx,by,det})=>{
            const u=((p.x-a)*by-(p.y-b)*bx)/det,v=((p.y-b)*ax-(p.x-a)*ay)/det;
            return u>=0 && u<=1 && v>=0 && v<=1;
          }))segment+=char;
        }
        if(segment.trim())excerpts.push(segment.trim());
      }
      return excerpts.join(' ').slice(0,240) || undefined;
    },
    annotations(page: number) {
      const slot = itemAt(slots, clampPage(page) - 1);
      const info = list(slot.snapshot?.pages)[0] ?? (slot.number === initial?.pageNumber ? initial : undefined);
      return info ? list(info.annotations) : undefined;
    },
    async image(page: number, print = false, cancellation?: AbortSignal, printComments?: boolean, printForms?:boolean, area?:{box:string;width:number;height:number}) {
      const slot = itemAt(slots, clampPage(page) - 1);
      const pending = cancellation ? AbortSignal.any([signal, cancellation]) : signal;
      const access = object(snapshot.pdfAccess);
      if (print ? access.print === false : access.copy === false) throw new Error(app.tr('pdfPageUnavailable'));
      const highQuality = print && access.printHigh === true;
      const scale=pdfImageScale(area??slot,highQuality);
      const result=await raster(slot,scale,pending,false,print,undefined,printComments,1,printForms,area?.box);
      const blob=await pdfImageBlob(app,result.canvas);
      if(print && access.printHigh!==false)await preparePrintRegions(blob,result.prepared,result.renderResources,result.canvas,scale,pending);
      return blob;
    },
  };
}
