import { renderPdfPageToCanvas } from '@mokrew/document/canvas/pdfCanvasDevice';
import { replacePdfImageUrls } from '@mokrew/document/canvas/images';
import { bindPageKeys, createPageControls } from './document-pages.js';
import type { PageMode } from './document-pages.js';
import { button, element, input } from './dom.js';
import type { MenuAction } from './dom.js';
import type { Workbench } from './web.js';
import { navigationItem } from './office-workbench.js';
import type { PdfSelection } from './office-workbench.js';
import { pdfImageContains, pdfImageTransformHandle } from './pdf-selection-transform.js';
import { createPdfInlineTextEditor, editablePdfInlineRun } from './pdf-inline-text.js';
import type { EditPdfInlineText, EditPdfInlineTextBlock } from './pdf-inline-text.js';
import { createPdfTextBlockTransform } from './pdf-text-block-transform.js';
import type { PdfTextBlockTransformChange } from './pdf-text-block-transform.js';
import { officeLabel, stringValue } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { startPdfPresentation } from './pdf-presentation.js';
import { bindPdfAnnotationDrawing } from './pdf-annotation-drawing.js';
import { pdfGlyphAt, pdfGlyphHitGeometry } from './pdf-glyph-hit.js';
import type { PdfGlyphHit } from './pdf-glyph-hit.js';
import { pdfInferredReadingQuality, showPdfAccessibleReading } from './pdf-accessible-reading.js';
import type { PdfReadingQuality } from './pdf-accessible-reading.js';
import { mountPdfRasterTiles, pdfRasterPreviewScale } from './pdf-raster-tiles.js';
import { pdfPathAt, pdfPathShapes } from './pdf-path-hit.js';
import type { PdfHitShape } from './pdf-path-hit.js';
import { containingPdfObjects, nextPdfObject, pdfObjectKey, pdfObjectPicks, updatePdfObjectSelection } from './pdf-object-picks.js';
import type { PdfObjectPick, PdfPickBox } from './pdf-object-picks.js';

type Fields = Record<string, unknown>;
type Scale = 'width' | 'page' | number;
type PdfMode = PageMode | 'spread' | 'spreadContinuous';
type Anchor = { page: number; offset: number; inline: number };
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
  tiles?: ReturnType<typeof mountPdfRasterTiles>;
  imagePreviews?: Map<string,string>;
};
type PageRow = { node: HTMLElement; members: Page[]; top: number; spacer?: HTMLElement };
type Options = {
  snapshot: Fields;
  restore?: PdfViewLocation;
  page: number;
  storage: string;
  signal: AbortSignal;
  select: (page: number) => void;
  read: (page: number, signal: AbortSignal, print?: boolean, layers?: Record<string, boolean>, printComments?: boolean) => Promise<Fields>;
  asset: (id: string, signal: AbortSignal) => Promise<string>;
  editing?: boolean;
  navigation?: HTMLElement;
  selectThumbnail?: (page: number, event: MouseEvent) => boolean;
  ready?: (page: number, projection: Fields) => void;
  status?: (page: number, count: number, label: string, zoom: number) => void;
  readingQuality?: (quality?: PdfReadingQuality) => void;
  picked?: (selection: PdfSelection) => void;
  resetFieldAction?: (fieldName: string, widgetId: string) => void;
  openEmbeddedLink?: (page:number,annotationId:string) => void;
  readClassicModel?: (annotationId:string, assetRef:string, signal:AbortSignal)=>Promise<Fields>;
  openClassicModelWindow?: (annotationId:string)=>void;
  annotationSelection?: () => Fields | undefined;
  objectSelection?: () => PdfSelection | undefined;
  transformImage?: (page:number,image:Fields,placement:Fields)=>void;
  editText?: EditPdfInlineText;
  editTextBlock?: EditPdfInlineTextBlock;
  transformTextBlock?: (pageNumber: number, block: Fields, change: PdfTextBlockTransformChange) => Promise<void>;
};
const object = (value: unknown): Fields => value && typeof value === 'object' ? value as Fields : {};
const list = (value: unknown) => Array.isArray(value) ? value.map(object) : [];
const value = (input: unknown) => typeof input === 'number' && Number.isFinite(input) ? input : 0;
const percent = (input: number) => Math.min(400, Math.max(25, input));
const clampOffset = (input: number) => Math.min(1, Math.max(0, input));
const pixelsPerPoint = 96 / 72;
const spreadGap = 12;

function safePdfLink(value: unknown, base?: unknown): URL | undefined {
  if (typeof value !== 'string' || !value.trim()) return;
  try {
    const link = new URL(value, typeof base === 'string' ? base : undefined);
    if (['https:', 'http:', 'mailto:'].includes(link.protocol)) return link;
  } catch { /* Leave malformed links unavailable. */ }
}

async function paintPdfPageProjection(app: Workbench, data: Fields, scale: number, devicePixelRatio: number,
  asset: (name: string) => Promise<string>, signal: AbortSignal) {
  signal.throwIfAborted();
  const page = list(data.pages)[0];
  if (!page) throw new Error(app.tr('pdfPageUnavailable'));
  const canvas = element('canvas', 'pdf-page');
  const prepared = await replacePdfImageUrls(page, asset);
  signal.throwIfAborted();
  await renderPdfPageToCanvas({
    canvas, page: prepared, renderResources: data.renderResources, scale, devicePixelRatio,
    signal, browserRuntime: { window, document },
  });
  signal.throwIfAborted();
  return { page, canvas, prepared, renderResources: data.renderResources };
}

function pdfImageScale(size: { width: number; height: number }, highQuality: boolean) {
  return Math.min(highQuality ? 300 / 72 : 2, (highQuality ? 4600 : 1800) / Math.max(size.width, size.height));
}

function pdfImageBlob(app: Workbench, canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(new Error(app.tr('pdfPageUnavailable'))), 'image/png'));
}

export async function renderPdfPrintPage(app: Workbench, data: Fields, size: { width: number; height: number }, highQuality: boolean,
  asset: (name: string) => Promise<string>, signal: AbortSignal): Promise<Blob> {
  const { canvas } = await paintPdfPageProjection(app, data, pdfImageScale(size, highQuality), 1, asset, signal);
  return pdfImageBlob(app, canvas);
}

export function mountPdfReader(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement, options: Options) {
  const { signal, snapshot } = options;
  const local = (caption: Caption) => officeLabel(app, caption);
  const inlineText = options.editing && options.editText && snapshot.pdfCertifiedAnnotationsOnly !== true
    ? createPdfInlineTextEditor({ signal, viewport, edit: options.editText, label: local(['编辑 PDF 文字', 'Edit PDF text']) }) : undefined;
  const visible = new Set<Page>();
  const popupVisibility = new Map<string, boolean>();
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
      snapshot: value(initial?.pageNumber) === index + 1 ? snapshot : undefined };
  });
  let ocrRegion: { page: number; bounds: [number, number, number, number] } | undefined;
  if (!slots.length) {
    viewport.append(element('div', 'editor-empty muted', app.tr('pdfPageUnavailable')));
    return;
  }
  const clampPage = (number: number) => Math.min(slots.length, Math.max(1, Math.floor(number) || 1));
  let current = clampPage(options.restore?.page ?? options.page);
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
  let stored: { scale?: Scale; page?: number; offset?: number; inline?: number; rotation?: number } = {};
  try { stored = JSON.parse(localStorage.getItem(options.storage) || '{}') ?? {} } catch { /* Use default fit. */ }
  let scaleMode: Scale = options.restore?.scale ?? (stored.scale === 'page' || typeof stored.scale === 'number' ? stored.scale : 'width');
  let viewRotation = options.restore?.rotation ?? (stored.rotation === 90 || stored.rotation === 180 || stored.rotation === 270 ? stored.rotation : 0);
  const zoomPercent = () => slots[current - 1]!.scale / pixelsPerPoint * 100;
  let queue = 0;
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
  const classicModels = new Map(list(snapshot.annotationIndex).filter(item=>item.subtype==='3D')
    .map(item=>[stringValue(item.id),object(item.specialized)]));
  const history: PdfViewLocation[] = [];
  const forward: PdfViewLocation[] = [];
  const pager = createPageControls(app, slots.length, jump, changeMode, app.tr('page'), turn);
  const spread = button(local(['对页', 'Facing pages']), () => changeMode('spread'), 'book-open');
  const spreadContinuous = button(local(['对页连续', 'Continuous facing pages']), () => changeMode('spreadContinuous'), 'panels-top-left');
  const coverControl = button(local(['独立封面', 'Separate cover']), () => {
    const anchor = readingAnchor();
    cover = !cover;
    localStorage.setItem(coverKey, String(cover));
    arrangePages();
    resize(anchor);
  }, 'book');
  pager.modes.append(spread, spreadContinuous, coverControl);
  const zoomInput = input(app.tr('zoomLevel'), '');
  zoomInput.dataset.zoom = '';
  const smaller = button(app.tr('zoomOut'), () => zoom(zoomPercent() - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => zoom(zoomPercent() + 10), 'plus');
  const fitWidth = button(app.tr('fitWidth'), () => zoom('width'), 'move-horizontal');
  const fitPage = button(app.tr('fitPage'), () => zoom('page'), 'maximize-2');
  const actualSize = button(app.tr('actualSize'), () => zoom(100), 'ratio');
  const zoomTools = element('div', 'page-controls');
  zoomTools.append(smaller, zoomInput, larger, fitWidth, fitPage, actualSize);
  const hand = button(local(['拖动画布', 'Pan pages']), () => {
    const enabled = !viewport.hasAttribute('data-pdf-pan');
    viewport.toggleAttribute('data-pdf-pan', enabled);
    hand.setAttribute('aria-pressed', String(enabled));
  }, 'hand');
  hand.setAttribute('aria-pressed', 'false');
  const rotateLeft = button(local(['逆时针旋转视图', 'Rotate view left']), () => rotateView(-90), 'rotate-ccw');
  const rotateRight = button(local(['顺时针旋转视图', 'Rotate view right']), () => rotateView(90), 'rotate-cw');
  zoomTools.append(hand, rotateLeft, rotateRight);
  toolbar.append(pager.bar, zoomTools);
  const navTools = element('div', 'page-controls pdf-navigation-tools');
  const back = button(local(['返回上一位置', 'Go back']), () => restoreLocation(history, forward), 'undo-2');
  const ahead = button(local(['前往下一位置', 'Go forward']), () => restoreLocation(forward, history), 'redo-2');
  back.disabled = ahead.disabled = true;
  if (labels.size) {
    const labelTitle = local(['按页标签跳转', 'Go to page label']);
    const label = button(labelTitle, event => {
      app.form(event.currentTarget as HTMLElement, [{ id: 'page', label: labelTitle, value: String(current),
        options: [...labels].map(([page, label]) => ({ value: String(page), label: label ? label + ' · ' + page : String(page) })) }],
      values => follow({ pageNumber: Number(values.page) }));
    }, undefined, 'pdf-current-label');
    label.dataset.hint = labelTitle;
    label.dataset.pdfPageLabel = '';
    label.textContent = labels.get(current) || String(current);
    navTools.append(label);
  }
  const bookmarks = list(snapshot.outline);
  if (bookmarks.length) navTools.append(button(local(['书签', 'Bookmarks']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, outlines(bookmarks));
  }, 'book-open'));
  const named = list(snapshot.namedDestinations);
  if (named.length) navTools.append(button(local(['命名目标', 'Named destinations']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, named.map(item => ({
      label: stringValue(item.name), disabled: !item.pageNumber, run: () => follow(item),
    })));
  }, 'signpost'));
  if (object(snapshot.pdfAccess).copy!==false) {
    const accessible=button(local(['辅助阅读','Accessible reading']),()=>showPdfAccessibleReading(app,accessible,current,slots.length,
      async (page,cancel)=>slots[page-1]?.snapshot ?? options.read(page,cancel),signal),'book-open-text');
    accessible.setAttribute('aria-haspopup','dialog');
    navTools.append(accessible);
  }
  navTools.append(back, ahead);
  toolbar.append(navTools);
  const fields = list(snapshot.formFields);
  const writableForm = object(snapshot.pdfAccess).form !== false;
  const indexedWidgets = new Map(fields.flatMap(field => list(field.widgets)
    .map(widget => [stringValue(widget.id), { field, widget }] as const)));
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
  const playback = element('div', 'page-controls');
  const presentationControl = button(local(['全屏放映', 'Full-screen presentation']), present, 'presentation');
  const autoScroll = button(local(['自动滚动', 'Auto-scroll']), () => {
    scrolling = !scrolling;
    syncPlayback();
  }, 'play');
  const scrollRate = button(local(['滚动速度', 'Scroll speed']), event => {
    app.popups.menu(event.currentTarget as HTMLElement, speeds.map(speed => ({
      label: `${speed} ${local(['像素/秒', 'px/s'])}`, ...(speed === scrollSpeed ? { icon: 'check' } : {}), run: () => {
        scrollSpeed = speed;
        localStorage.setItem(speedKey, String(speed));
      },
    })));
  }, 'gauge');
  playback.append(presentationControl, autoScroll, scrollRate);
  toolbar.append(playback);
  zoomInput.addEventListener('change', () => {
    const amount = Number(zoomInput.value.replace(/%\s*$/u, '').trim());
    if (Number.isFinite(amount) && amount > 0) zoom(amount);
    else controls();
  });
  zoomInput.addEventListener('keydown', event => {
    if (event.key === 'Enter') { event.preventDefault(); zoomInput.blur() }
  });

  function controls(): void {
    pager.update(current, paired() ? undefined : mode as PageMode);
    spread.setAttribute('aria-pressed', String(mode === 'spread'));
    spreadContinuous.setAttribute('aria-pressed', String(mode === 'spreadContinuous'));
    coverControl.setAttribute('aria-pressed', String(cover));
    coverControl.hidden = !paired();
    const currentZoom = Math.round(zoomPercent());
    if (document.activeElement !== zoomInput) zoomInput.value = currentZoom + '%';
    smaller.disabled = currentZoom <= 25;
    larger.disabled = currentZoom >= 400;
    fitWidth.setAttribute('aria-pressed', String(scaleMode === 'width'));
    fitPage.setAttribute('aria-pressed', String(scaleMode === 'page'));
    actualSize.setAttribute('aria-pressed', String(scaleMode === 100));
    const badge = navTools.querySelector('[data-pdf-page-label]');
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
    localStorage.setItem(options.storage, JSON.stringify({ page: current, offset, inline, scale: scaleMode, rotation: viewRotation }));
  }
  function position(): { page: number; offset: number } {
    if (paged()) {
      const slot = slots[current - 1]!;
      return { page: current, offset: Math.min(1, viewport.scrollTop / Math.max(1, slot.stage.clientHeight)) };
    }
    const bottom = viewport.scrollHeight - viewport.clientHeight;
    const top = viewport.scrollTop + 8;
    let left = 0;
    let right = rows.length - 1;
    while (left < right) {
      const middle = Math.ceil((left + right) / 2);
      if (rows[middle]!.top <= top) left = middle;
      else right = middle - 1;
    }
    const atEnd = bottom > 0 && viewport.scrollTop >= bottom - 1;
    const index = atEnd ? rows.length - 1 : left;
    const row = rows[index]!;
    const slot = rowByPage[current - 1] === index ? slots[current - 1]! : atEnd ? row.members.at(-1)! : row.members[0]!;
    return { page: slot.number, offset: Math.max(0, Math.min(1, (top - slot.top) / Math.max(1, slot.stage.clientHeight))) };
  }
  function moved(): void {
    if (!mounted || presenting || viewport.clientWidth !== measuredWidth || viewport.clientHeight !== measuredHeight) return;
    refreshTiles();
    if (appliedScroll !== undefined) {
      const atTarget = Math.abs(viewport.scrollTop - appliedScroll.top) < 1
        && Math.abs(viewport.scrollLeft - appliedScroll.left) < 1;
      appliedScroll = undefined;
      if (atTarget) return;
    }
    const anchor = position();
    current = anchor.page;
    const selected = slots[current - 1]!.stage.getBoundingClientRect();
    const middle = viewport.getBoundingClientRect().left + viewport.clientWidth / 2;
    remember(anchor.offset, selected.width ? clampOffset((middle - selected.left) / selected.width) : viewedInline);
    controls();
  }
  function paired(): boolean { return mode === 'spread' || mode === 'spreadContinuous' }
  function paged(): boolean { return mode === 'single' || mode === 'spread' }
  function turn(page: number, step: number): number {
    if (!paired()) return page + step;
    return rows[rowByPage[page - 1]! + step]?.members[0]?.number ?? (step < 0 ? 0 : slots.length + 1);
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
      rows.push({ node, members, spacer, top: 0 });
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
    const page = slots[current - 1]!;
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
    resize({ ...anchor, inline: updated.x, offset: updated.y });
  }
  function resize(anchor = readingAnchor()): void {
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
      const rowWidth = sizes.reduce((sum, paper) => sum + paper.width, row.spacer ? sizes[0]!.width : 0);
      const rowHeight = Math.max(...sizes.map(paper => paper.height));
      const scale = typeof scaleMode === 'number' ? pixelsPerPoint * percent(scaleMode) / 100
        : scaleMode === 'page' ? Math.min(width / rowWidth, height / rowHeight) : width / rowWidth;
      for (const [index, page] of row.members.entries()) {
        const paper = sizes[index]!;
        page.scale = scale;
        page.stage.style.inlineSize = paper.width * scale + 'px';
        page.stage.style.aspectRatio = paper.width + ' / ' + paper.height;
        page.surface.style.inlineSize = page.width * scale + 'px';
        page.surface.style.blockSize = page.height * scale + 'px';
        page.surface.style.transform = 'translate(-50%, -50%) rotate(' + viewRotation + 'deg)';
      }
      if (row.spacer) row.spacer.style.inlineSize = sizes[0]!.width * scale + 'px';
    }
    const origin = viewport.getBoundingClientRect().top - viewport.scrollTop;
    for (const row of rows) {
      row.top = row.node.getBoundingClientRect().top - origin;
      for (const page of row.members) page.top = row.top;
    }
    jump(anchor.page, anchor.offset, anchor.inline);
    pump();
  }
  function zoom(mode: Scale): void {
    const anchor = readingAnchor();
    scaleMode = typeof mode === 'number' ? percent(mode) : mode;
    resize(anchor);
  }

  function canScroll(): boolean { return scrolling && mounted && !presenting && !paged() && !document.hidden && !signal.aborted }
  function syncPlayback(): void {
    autoScroll.hidden = scrollRate.hidden = paged();
    autoScroll.setAttribute('aria-pressed', String(scrolling));
    if (canScroll()) {
      if (!scrollFrame) {
        scrollTime = 0;
        scrollRemainder = 0;
        scrollFrame = requestAnimationFrame(scroll);
      }
    } else {
      cancelAnimationFrame(scrollFrame);
      scrollFrame = 0;
    }
  }
  function scroll(now: number): void {
    scrollFrame = 0;
    if (!canScroll()) return;
    if (scrollTime) scrollRemainder += scrollSpeed * Math.min(50, now - scrollTime) / 1000;
    scrollTime = now;
    const movement = Math.floor(scrollRemainder);
    scrollRemainder -= movement;
    viewport.scrollTop += movement;
    if (viewport.scrollTop >= viewport.scrollHeight - viewport.clientHeight - 1) {
      scrolling = false;
      syncPlayback();
    } else scrollFrame = requestAnimationFrame(scroll);
  }
  function present(): void {
    if (presenting) return;
    const anchor = location();
    presenting = true;
    syncPlayback();
    const layerConfig = object(object(snapshot.optionalContent).defaultConfig);
    const radioGroups: string[][] = Array.isArray(layerConfig.radioButtonGroups)
      ? layerConfig.radioButtonGroups.filter(Array.isArray).map(group => group.filter(id => typeof id === 'string')) : [];
    const layers = Object.fromEntries(Object.entries(object(snapshot.layerVisibility))
      .filter((entry): entry is [string, boolean] => typeof entry[1] === 'boolean'));
    startPdfPresentation(app, { page: current, count: slots.length, signal,
      settings: page => object(slots[page - 1]?.info.presentation),
      layers, radioGroups,
      read: async (page, cancellation, overrides) => {
        const slot = slots[page - 1]!;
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

  function outlines(items: Fields[]): MenuAction[] {
    return items.map(item => {
      const children = outlines(list(item.items));
      const run = () => follow(item);
      return {
        label: stringValue(item.title) || local(['书签', 'Bookmark']),
        disabled: !item.pageNumber && !children.length,
        run,
        ...(children.length ? { children: item.pageNumber ? [
          { label: local(['跳到此书签', 'Go to this bookmark']), run }, ...children,
        ] : children } : {}),
      };
    });
  }
  function readingAnchor(): Anchor { return { page: current, offset: viewedOffset, inline: viewedInline } }
  function location(): PdfViewLocation { return { ...readingAnchor(), scale: scaleMode, rotation: viewRotation, mode, cover } }
  function restoreLocation(from: PdfViewLocation[], to: PdfViewLocation[]): void {
    const target = from.pop();
    if (!target) return;
    to.push(location());
    scaleMode = target.scale;
    resize(target);
  }
  function follow(target: Fields, rememberLocation = true): void {
    const page = slots[value(target.pageNumber) - 1];
    if (!page) return;
    const prior = location();
    if (rememberLocation) {
      history.push(prior);
      if (history.length > 100) history.shift();
      forward.length = 0;
    }
    const args = Array.isArray(target.parameters) ? target.parameters : [];
    const fit = stringValue(target.fit);
    let offset = 0;
    let horizontal: number | undefined;
    const [left, bottom, right, top] = pageBox(page);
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
    if (fit === 'FitR' && args.length === 4 && args.every(item => Number.isFinite(item))) {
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

  async function raster(slot: Page, scale: number, cancellation: AbortSignal, retain = true, print = false, layers?: Record<string, boolean>, printComments?: boolean) {
    const data = print || layers ? await options.read(slot.number, cancellation, print, layers, printComments)
      : slot.snapshot ?? await options.read(slot.number, cancellation);
    cancellation.throwIfAborted();
    if (retain) slot.snapshot = data;
    return paintPdfPageProjection(app, data, scale, retain ? window.devicePixelRatio : 1,
      name => options.asset(name, cancellation), cancellation);
  }
  const textTargets = new WeakMap<HTMLElement, Fields>();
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
  function glyphAt(slot: Page, point: {x:number;y:number}) {
    if (!glyphTester) return;
    const paper=onPaper(slot,point.x,point.y);
    const x=paper.x*slot.width, y=(1-paper.y)*slot.height;
    for (const span of Array.from(slot.stage.querySelectorAll<HTMLElement>('[data-office-pdf-text]')).reverse()) {
      let glyphs=glyphTargets.get(span);
      if (!glyphTargets.has(span)) {
        glyphs=pdfGlyphHitGeometry(textTargets.get(span)?.glyphHitShapes);
        glyphTargets.set(span,glyphs);
      }
      if (glyphs && pdfGlyphAt(glyphTester,glyphs,x,y)) return span;
    }
  }
  window.document.addEventListener('copy', event => {
    const selection=window.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed || !event.clipboardData) return;
    const range=selection.getRangeAt(0);
    if (!viewport.contains(range.startContainer) || !viewport.contains(range.endContainer)) return;
    const pieces: {text:string;line:string}[]=[];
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
      pieces.push({text:typeof item.actualText==='string' ? item.actualText : word.slice(start,end),line});
    }
    if (!pieces.length) return;
    event.preventDefault();
    if (object(snapshot.pdfAccess).copy===false) return;
    const text=pieces.map((piece,index)=>(index>0 && piece.line!==pieces[index-1]!.line?'\n':'')+piece.text).join('');
    event.clipboardData.setData('text/plain',text);
  },{signal});
  async function draw(slot: Page, scale: number, cancellation: AbortSignal): Promise<void> {
    const fresh = !slot.snapshot;
    const ratio=window.devicePixelRatio;
    const overviewScale=pdfRasterPreviewScale(slot,scale,ratio);
    const { page, canvas, prepared, renderResources } = await raster(slot, overviewScale, cancellation);
    if (options.editing) {
      slot.imagePreviews = new Map(list(prepared.images).flatMap(image => {
        const key = pdfObjectKey('image',image);
        const url = stringValue(image.imageUrl);
        return key && url.startsWith('data:image/') ? [[key,url] as const] : [];
      }));
    }
    slot.tiles?.dispose();
    slot.tiles=overviewScale<scale ? mountPdfRasterTiles(slot.stage,viewport,prepared,renderResources,scale,ratio) : undefined;
    function attachTiles() {
      if (!slot.tiles) return;
      canvas.after(slot.tiles.layer);
      slot.tiles.refresh(viewRotation);
    }
    if (slot.number===current) options.readingQuality?.(pdfInferredReadingQuality(page));
    const painted = slot.stage.querySelector('canvas.pdf-page');
    if (!fresh && painted && slot.stage.querySelector('.pdf-text')) {
      painted.replaceWith(canvas);
      attachTiles();
      return;
    }
    options.ready?.(slot.number,page);
    const layer = element('div', 'pdf-text');
    const selection = options.objectSelection?.();
    const measure = canvas.getContext('2d');
    const imagePage = list(page.images).some(image => image.inPageResources !== false);
    const runs: { span: HTMLElement; size: number; width: number; angle: number }[] = [];
    let hasTextEntry = false;
    for (const item of list(page.textItems)) {
      if (typeof item.text !== 'string' || !item.text) continue;
      const span = element('span', '', item.text);
      if (item.source === 'ocr') span.dataset.pdfTextSource = 'ocr';
      if (typeof object(item.ocrBlock).ref === 'string') span.dataset.pdfOcrBlock = String(object(item.ocrBlock).ref);
      const { requestedName, substituteName } = object(item.fontSubstitution);
      if (typeof requestedName === 'string' && typeof substituteName === 'string') {
        span.title = local(['字体替代', 'Font substitution']) + ' · ' + requestedName + ' → ' + substituteName;
        span.dataset.pdfFontSubstitute = substituteName;
      }
      textTargets.set(span, item);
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
      }
      const size = Math.max(1, value(item.height));
      span.style.left = value(item.x) / slot.width * 100 + '%';
      span.style.top = (slot.height - value(item.y) - size) / slot.height * 100 + '%';
      span.style.fontSize = size / slot.width * 100 + 'cqw';
      const transform = Array.isArray(item.transform) ? item.transform : [];
      runs.push({ span, size, width: value(item.width), angle: -Math.atan2(value(transform[1]), value(transform[0])) });
      layer.append(span);
    }
    slot.surface.replaceChildren(canvas, layer);
    attachTiles();
    const annotations = list(page.annotations);
    const parentsByPopup = new Map(annotations.filter(item => typeof item.popupRef === 'string').map(item => [item.popupRef, item]));
    for (const annotation of annotations) {
      if (annotation.subtype !== 'Popup') continue;
      const parent = parentsByPopup.get(annotation.ref);
      if (!parent || annotation.parentRef && annotation.parentRef !== parent.ref) continue;
      const box = annotation.rect;
      if (!Array.isArray(box) || box.length !== 4 || !box.every(Number.isFinite)) continue;
      const id = stringValue(annotation.id);
      const presentation = object(annotation.popupPresentation);
      const label = stringValue(presentation.title) || local(['批注', 'Comment']);
      const note = element('section', 'pdf-popup-note');
      note.dataset.pdfPopup = id;
      note.setAttribute('role', 'group');
      note.setAttribute('aria-label', label);
      const heading = element('div', 'pdf-popup-heading');
      const color = presentation.color;
      if (Array.isArray(color) && color.every(Number.isFinite)) {
        const channels = color.length === 1 ? Array(3).fill(color[0]) : color.length === 4
          ? color.slice(0, 3).map(channel => (1 - channel) * (1 - color[3])) : color;
        if (channels.length === 3) heading.style.setProperty('--pdf-popup-color', `rgb(${channels.map(channel => channel * 255).join(' ')})`);
      }
      const content = element('div', 'pdf-popup-content', stringValue(presentation.contents));
      if (typeof presentation.language === 'string') content.lang = presentation.language;
      const parentBox = parent?.rect;
      const trigger = !options.editing && Array.isArray(parentBox) && parentBox.length === 4 && parentBox.every(Number.isFinite)
        ? button(local(['打开批注 · ', 'Open comment · ']) + label, () => setOpen(note.hidden), undefined, 'pdf-internal-link')
        : undefined;
      if (trigger) {
        trigger.textContent = '';
        trigger.dataset.pdfPopupTrigger = id;
        placeOnPaper(trigger, slot, parentBox as number[]);
        slot.surface.append(trigger);
      }
      function setOpen(open: boolean) {
        popupVisibility.set(id, open);
        note.hidden = !open;
        trigger?.setAttribute('aria-expanded', String(open));
      }
      function closePopup() {
        setOpen(false);
        trigger?.focus({ preventScroll: true });
      }
      note.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
          event.stopPropagation();
          closePopup();
        }
      });
      heading.append(element('strong', '', label), button(local(['关闭批注', 'Close comment']), closePopup, 'x'));
      note.append(heading, content);
      placeOnPaper(note, slot, box);
      note.hidden = !(popupVisibility.get(id) ?? annotation.open === true);
      trigger?.setAttribute('aria-expanded', String(!note.hidden));
      slot.surface.append(note);
    }
    const widths = runs.map(({ span, size }) => {
      const laidOut = span.offsetWidth / slot.scale;
      if (laidOut > 0 || !measure) return laidOut;
      measure.font = size + 'px sans-serif';
      return measure.measureText(span.textContent ?? '').width;
    });
    for (const [index, { span, width, angle }] of runs.entries()) {
      const laidOut = widths[index]!;
      if (laidOut > 0 && width > 0) span.style.transform = 'rotate(' + angle + 'rad) scaleX(' + width / laidOut + ')';
    }
    if (selection?.page === slot.number && selection.text && !selection.selectedText) highlightTextBlock(slot, selection.text);
    if (options.resetFieldAction) {
      const visible = new Set(list(page.annotations).map(item => item.id));
      for (const field of list(slot.snapshot?.formFields ?? snapshot.formFields)) {
        if (field.type !== 'Btn' || !(value(field.flags) & (1 << 16)) || (value(field.flags) & 1) || !stringValue(field.name)) continue;
        for (const widget of list(field.widgets)) {
          const rect = widget.rect;
          if (widget.pageNumber !== slot.number || !visible.has(widget.id) || object(widget.action).type !== 'ResetForm'
            || !Array.isArray(rect) || rect.length !== 4 || !rect.every(entry => typeof entry === 'number')) continue;
          const caption = stringValue(object(widget.appearanceCharacteristics).normalCaption ?? field.alternateName ?? field.name);
          const buttonLabel = local(['重置表单 · ', 'Reset form · ']) + caption;
          const control = button(buttonLabel, () => options.resetFieldAction?.(stringValue(field.name), stringValue(widget.id)), undefined, 'pdf-internal-link');
          control.textContent = '';
          control.dataset.pdfFormAction = stringValue(widget.id);
          placeOnPaper(control, slot, rect);
          slot.surface.append(control);
        }
      }
    }
    if (!options.editing) for (const item of list(page.annotations)) {
      if (item.subtype==='3D') mountClassicModel(slot,item);
      const target = object(item.destination);
      const box = item.rect;
      const action = object(item.action);
      const url = action.type === 'URI' ? safePdfLink(action.uri, action.baseUri) : undefined;
      const embedded=options.openEmbeddedLink && action.type==='GoToE' && !action.file && list(action.targets).length>0;
      if (item.subtype !== 'Link' || !(target.pageNumber || url || embedded) || !Array.isArray(box) || box.length !== 4
        || !box.every(entry => typeof entry === 'number') || value(item.flags) & (2 | 32)) continue;
      const description=stringValue(item.contents).trim().slice(0,160);
      const label = target.pageNumber ? local(['跳到 PDF 第 ', 'Go to PDF page ']) + target.pageNumber
        : embedded ? local(['打开内嵌 PDF 页面','Open embedded PDF page'])+(description ? ' · '+description : '')
        : local(['打开链接 · ', 'Open link · ']) + url!.href;
      const link = button(label, () => {
        if (target.pageNumber) follow(target);
        else if (url) window.open(url.href, '_blank', 'noopener,noreferrer');
        else if (embedded) options.openEmbeddedLink?.(slot.number,stringValue(item.id));
      }, undefined, 'pdf-internal-link');
      link.textContent = '';
      link.setAttribute('role', 'link');
      link.dataset.pdfLink = stringValue(item.id);
      placeOnPaper(link, slot, box);
      slot.surface.append(link);
    }
    const selected = options.annotationSelection?.();
    if (selected?.pageNumber === slot.number) highlightAnnotation(slot, selected);
    if (selection?.page===slot.number) {
      if (selection.image) highlightImage(slot,selection.image);
      if (selection.objects?.length) paintGraphicSelection(slot,selection.objects);
      if (selection.nativeTextRange) {
        const find = (point: { item:Fields; offset:number }) => {
          const match=runs.find(({span})=>{
            const item=textTargets.get(span);
            if (item?.text!==point.item.text) return false;
            const current=object(item?.editTarget), saved=object(point.item.editTarget);
            if (typeof saved.nodeId === 'string' && typeof current.nodeId === 'string') {
              return current.nodeId === saved.nodeId && current.documentId === saved.documentId
                && current.textOperandIndex === saved.textOperandIndex && item?.x===point.item.x && item?.y===point.item.y;
            }
            if (item?.x!==point.item.x || item?.y!==point.item.y) return false;
            return ['streamObjectNumber','streamGenerationNumber','operatorIndex','textOperandIndex']
              .every(key=>current[key]===saved[key]);
          })?.span.firstChild;
          return match instanceof Text && point.offset>=0 && point.offset<=match.length ? match : undefined;
        };
        const {anchor,focus}=selection.nativeTextRange;
        const from=find(anchor), to=find(focus);
        if (from && to) window.getSelection()?.setBaseAndExtent(from,anchor.offset,to,focus.offset);
      }
    }
    if (canHighlight) {
      for (const item of list(page.annotations)) {
        const linked = indexedWidgets.get(stringValue(item.id));
        if (!linked?.field.terminal || value(linked.field.flags) & 1 || value(item.flags) & (2 | 32)
          || !Array.isArray(item.rect) || item.rect.length !== 4) continue;
        const mark = element('div', 'pdf-form-field-highlight');
        mark.dataset.pdfFormHighlight = stringValue(item.id);
        mark.setAttribute('aria-hidden', 'true');
        placeOnPaper(mark, slot, item.rect);
        slot.surface.append(mark);
      }
    }
    if (ocrRegion?.page === slot.number) paintOcrRegion(slot, ocrRegion.bounds);
  }
  function placeOnPaper(node: HTMLElement, slot: Page, box: number[]): void {
    const a = onPaper(slot, box[0]!, box[1]!);
    const b = onPaper(slot, box[2]!, box[3]!);
    node.style.left = Math.min(a.x, b.x) * 100 + '%';
    node.style.top = Math.min(a.y, b.y) * 100 + '%';
    node.style.width = Math.abs(a.x - b.x) * 100 + '%';
    node.style.height = Math.abs(a.y - b.y) * 100 + '%';
  }
  function mountClassicModel(slot: Page, annotation: Fields): void {
    const id=stringValue(annotation.id);
    const details=classicModels.get(id);
    const asset=object(details?.asset);
    const ref=stringValue(asset.ref);
    const load=options.readClassicModel;
    const box=details?.displayBox ?? annotation.rect;
    if (!load || !ref || asset.modelPreview!=='static-u3d' || value(annotation.flags)&(2|32)
      || !Array.isArray(box) || box.length!==4 || !box.every(point=>typeof point==='number' && Number.isFinite(point))) return;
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
  function paintOcrRegion(slot: Page, bounds: [number, number, number, number]) {
    viewport.querySelector('.pdf-ocr-region')?.remove();
    const mark = element('div', 'pdf-ocr-region');
    mark.setAttribute('aria-hidden', 'true');
    mark.style.left = bounds[0] / slot.width * 100 + '%';
    mark.style.top = (slot.height - bounds[3]) / slot.height * 100 + '%';
    mark.style.width = (bounds[2] - bounds[0]) / slot.width * 100 + '%';
    mark.style.height = (bounds[3] - bounds[1]) / slot.height * 100 + '%';
    slot.surface.append(mark);
  }
  function showOcrRegion(page: number, bounds: [number, number, number, number]) {
    const slot = slots[page-1];
    if (!slot) return;
    ocrRegion = { page, bounds };
    const first = turned(bounds[0] / slot.width, (slot.height - bounds[3]) / slot.height, viewRotation);
    const last = turned(bounds[2] / slot.width, (slot.height - bounds[1]) / slot.height, viewRotation);
    jump(page, Math.max(0, Math.min(first.y, last.y) - .1));
    paintOcrRegion(slot,bounds);
  }

  function pageBox(slot: Page): [number, number, number, number] {
    const box = slot.info.cropBox;
    if (Array.isArray(box) && box.length === 4 && box.every(item => typeof item === 'number')) return box as [number, number, number, number];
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
  function pointOnPage(slot: Page, x: number, y: number): { x: number; y: number } {
    const bounds = slot.stage.getBoundingClientRect();
    const unit = value(slot.info.userUnit) || 1;
    const paper = turned((x - bounds.left) / Math.max(1, bounds.width), (y - bounds.top) / Math.max(1, bounds.height), (360 - viewRotation) % 360);
    const left = paper.x * slot.width / unit;
    const bottom = (1 - paper.y) * slot.height / unit;
    const crop = pageBox(slot);
    if (slot.info.rotation === 90) return { x: crop[2]! - bottom, y: crop[1]! + left };
    if (slot.info.rotation === 180) return { x: crop[2]! - left, y: crop[3]! - bottom };
    if (slot.info.rotation === 270) return { x: crop[0]! + bottom, y: crop[3]! - left };
    return { x: crop[0]! + left, y: crop[1]! + bottom };
  }
  let pan: { id: number; x: number; y: number; left: number; top: number } | undefined;
  viewport.addEventListener('pointerdown', event => {
    if (event.button !== 0 || !viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing')
      || event.target instanceof HTMLElement && event.target.closest('button, input, a')) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    viewport.setPointerCapture(event.pointerId);
    pan = { id: event.pointerId, x: event.clientX, y: event.clientY, left: viewport.scrollLeft, top: viewport.scrollTop };
    viewport.setAttribute('data-pdf-panning', '');
  }, { capture: true, signal });
  viewport.addEventListener('pointermove', event => {
    if (pan?.id !== event.pointerId) return;
    viewport.scrollLeft = pan.left + pan.x - event.clientX;
    viewport.scrollTop = pan.top + pan.y - event.clientY;
  }, { signal });
  for (const kind of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) {
    viewport.addEventListener(kind, event => {
      if (pan?.id !== event.pointerId) return;
      event.stopImmediatePropagation();
      pan = undefined;
      viewport.removeAttribute('data-pdf-panning');
    }, { capture: true, signal });
  }
  const drawAnnotation = bindPdfAnnotationDrawing(viewport, signal, event => {
    const stage = event.target instanceof Element ? event.target.closest<HTMLElement>('.pdf-stage') : undefined;
    const slot = slots[Number(stage?.dataset.page) - 1];
    if (!slot || !stage) return;
    const rect = stage.getBoundingClientRect();
    const x = Math.max(rect.left, Math.min(rect.right, event.clientX));
    const y = Math.max(rect.top, Math.min(rect.bottom, event.clientY));
    return { stage, page: slot.number, bounds: pageBox(slot), point: pointOnPage(slot, x, y), toPaper: point => screenPoint(slot, point.x, point.y) };
  });
  function highlightAnnotation(slot: Page, annotation: Fields) {
    viewport.querySelector('.pdf-selected-annotation')?.remove();
    const box = annotation.rect;
    if (!Array.isArray(box) || box.length !== 4 || !box.every(x => typeof x === 'number')) return;
    const outline = element('div', 'pdf-selected-annotation');
    outline.dataset.annotationId = stringValue(annotation.id);
    outline.setAttribute('aria-hidden', 'true');
    placeOnPaper(outline, slot, box);
    slot.surface.append(outline);
  }
  function showAnnotation(annotation: Fields): void {
    const slot = slots[value(annotation.pageNumber) - 1];
    if (!slot) return;
    const rect = annotation.rect;
    const offset = Array.isArray(rect) && rect.length === 4 && rect.every(x => typeof x === 'number')
      ? Math.min(screenPoint(slot, rect[0]!, rect[1]!).y, screenPoint(slot, rect[2]!, rect[3]!).y) : 0;
    jump(slot.number, Math.max(0, offset - .12));
    highlightAnnotation(slot, annotation);
  }
  function paperCoordinates(slot: Page, point: { x:number; y:number }) {
    const paper = onPaper(slot,point.x,point.y);
    return { x:paper.x*slot.width, y:(1-paper.y)*slot.height };
  }
  function imageAtPoint(slot: Page, content: Fields | undefined, point: { x:number; y:number }) {
    const paper = paperCoordinates(slot,point);
    return list(content?.images).findLast(image=>pdfImageContains(image,paper));
  }
  function annotationAtPoint(content: Fields | undefined, point: { x:number; y:number }) {
    return list(content?.annotations).findLast(item => {
      const rect = item.rect;
      return item.screenVisible!==false && !(value(item.flags) & (2 | 32)) && Array.isArray(rect)
        && point.x >= rect[0] && point.x <= rect[2] && point.y >= rect[1] && point.y <= rect[3];
    });
  }
  function graphicAboveImage(slot: Page, content: Fields | undefined, point: { x:number; y:number }, image?: Fields) {
    if (!content || !glyphTester) return;
    const paper = paperCoordinates(slot,point);
    const candidate = pdfPathAt(glyphTester,graphicsPaths(content),paper.x,paper.y,slot.scale);
    const imageSource = object(image?.editTarget);
    if (candidate && (!image || typeof image.paintOrder === 'number' && value(candidate.paintOrder)>image.paintOrder
        || Boolean(candidate.formName) && image.inPageResources === false
        || image.paintOrder === undefined && candidate.streamObjectNumber===imageSource.streamObjectNumber
          && value(candidate.operatorIndex)>value(imageSource.operatorIndex))) return candidate;
  }
  let imageFrame: AbortController | undefined;
  function highlightImage(slot: Page, image?: Fields): void {
    imageFrame?.abort();
    imageFrame = undefined;
    viewport.querySelector('.pdf-image-transform')?.remove();
    if (!image || !options.transformImage) return;
    const imageKey = pdfObjectKey('image',image);
    const owner = new AbortController();
    const frameSignal = AbortSignal.any([owner.signal,signal]);
    const frame=pdfImageTransformHandle(image,{onPaper:point=>({ x:point.x/slot.width, y:1-point.y/slot.height }),
      fromScreen:(x,y)=>paperCoordinates(slot,pointOnPage(slot,x,y)),signal:frameSignal,
      preview:imageKey && slot.imagePreviews?.get(imageKey)},([u,v])=>local([
        ['调整图片左下角','调整图片右下角','调整图片左上角','调整图片右上角'][u+2*v]!,
        ['Resize image from bottom left','Resize image from bottom right','Resize image from top left','Resize image from top right'][u+2*v]!,
      ]),placement=>options.transformImage?.(slot.number,image,placement));
    if (!frame) return;
    imageFrame = owner;
    slot.surface.append(frame.element);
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
  }
  function textBlockForRun(slot: Page, run?: Fields) {
    if (typeof run?.textBlockId !== 'string') return;
    const page = list(slot.snapshot?.pages)[0];
    const block = list(page?.textBlocks).find(item => item.id === run.textBlockId);
    const bounds = block?.bounds;
    if (!block || !Array.isArray(bounds) || bounds.length !== 4 || !bounds.every(Number.isFinite)) return;
    return { block, bounds: bounds as [number, number, number, number] };
  }
  function highlightTextBlock(slot: Page, run?: Fields): void {
    clearTextBlockFrame();
    const transform = options.transformTextBlock;
    if (!options.editing || snapshot.pdfCertifiedAnnotationsOnly === true || !transform || inlineText?.owns(slot.surface)) return;
    const target = textBlockForRun(slot,run);
    if (!target || target.block.canMove !== true && target.block.canResize !== true) return;
    const { block, bounds } = target;
    const appearance = object(run?.editorAppearance);
    const ink = appearance.color;
    const color = Array.isArray(ink) && ink.length === 3 && ink.every(Number.isFinite)
      ? 'rgb(' + ink.map(channel=>Math.round(channel*255)).join(',') + ')' : undefined;
    textBlockFrame = new AbortController();
    const frame = createPdfTextBlockTransform({
      block: { bounds, canMove: block.canMove === true, canResize: block.canResize === true },
      preview: typeof block.text === 'string' ? {text:block.text,
        fontFamily:stringValue(appearance.fontName ?? run?.fontName),fontSize:value(run?.fontSize),
        fontWeight:appearance.bold===true ? 700 : 400,fontStyle:appearance.italic===true ? 'italic' : 'normal',
        color,opacity:typeof appearance.opacity==='number' ? appearance.opacity : undefined,
      } : undefined,
      toPaper: (x,y) => onPaper(slot,x,y), fromScreen: (x,y) => pointOnPage(slot,x,y),
      commit: change => transform(slot.number,block,change),
      labels: {
        move: local(['移动文字块', 'Move text block']),
        resizeStart: local(['调整文字块起始边界', 'Resize text block from start']),
        resizeEnd: local(['调整文字块结束边界', 'Resize text block from end']),
      },
      signal: AbortSignal.any([textBlockFrame.signal,signal]),
    });
    slot.surface.append(frame);
  }
  function activeGraphics(slot: Page): readonly PdfObjectPick[] {
    const selection=options.objectSelection?.();
    return selection?.page===slot.number ? selection.objects ?? [] : [];
  }
  function paintGraphicSelection(slot: Page, objects: readonly PdfObjectPick[]) {
    viewport.querySelectorAll('.pdf-object-selection').forEach(node=>node.remove());
    for (const {kind,bounds} of objects) {
      if (kind==='image' && objects.length===1) continue;
      const [left,bottom,right,top]=bounds;
      const frame=element('div','pdf-object-selection');
      frame.dataset.kind=kind;
      frame.setAttribute('aria-hidden','true');
      Object.assign(frame.style,{
        left:left/slot.width*100+'%', top:(1-top/slot.height)*100+'%',
        width:(right-left)/slot.width*100+'%', height:(top-bottom)/slot.height*100+'%',
      });
      slot.surface.append(frame);
    }
  }
  if (options.editing) {
    viewport.tabIndex=0;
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
      paintGraphicSelection(slot,[focused]);
      highlightImage(slot,focused.kind==='image' ? focused.value : undefined);
      clearTextBlockFrame();
      options.picked?.({page:slot.number,objects:[focused],[focused.kind]:focused.value});
    },{signal});
  }
  type TextPoint = { node:Text; offset:number };
  function textPoint(stage:HTMLElement,x:number,y:number,closest:boolean): TextPoint | undefined {
    const range=document.caretRangeFromPoint(x,y);
    const target=range?.startContainer;
    if (target instanceof Text && stage.contains(target) && target.parentElement?.closest('.pdf-text')
        && !target.parentElement?.closest('[data-pdf-nonpainting-text]')) {
      return {node:target,offset:range!.startOffset};
    }
    if (!closest) return;
    let found: {point:TextPoint;distance:number}|undefined;
    for (const span of stage.querySelectorAll<HTMLElement>('.pdf-text span:not([data-pdf-nonpainting-text])')) {
      if (!(span.firstChild instanceof Text)) continue;
      const bounds=span.getBoundingClientRect();
      const dx=Math.max(bounds.left-x,x-bounds.right,0);
      const dy=Math.max(bounds.top-y,y-bounds.bottom,0);
      const distance=Math.hypot(dx,dy);
      if (found && distance>=found.distance) continue;
      const fraction=Math.max(0,Math.min(1,(x-bounds.left)/Math.max(1,bounds.width)));
      found={point:{node:span.firstChild,offset:Math.round(span.firstChild.length*fraction)},distance};
    }
    return found?.point;
  }
  if (inlineText) {
    const selector = '[data-pdf-inline-text-target]';
    function activate(span: HTMLElement, pointer?: MouseEvent): void {
      const stage = span.closest<HTMLElement>('.pdf-stage');
      const slot = slots[Number(stage?.dataset.page) - 1];
      const run = editablePdfInlineRun(textTargets.get(span));
      if (!slot || !run || viewport.hasAttribute('data-pdf-pan') || viewport.hasAttribute('data-pdf-drawing')) return;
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
      clearTextBlockFrame();
      const editTextBlock = options.editTextBlock;
      const target = editTextBlock && textBlockForRun(slot,run);
      const offset = typeof run.textBlockStart === 'number' && Number.isSafeInteger(run.textBlockStart) ? run.textBlockStart : 0;
      if (editTextBlock && target?.block.canEditText === true && typeof target.block.text === 'string') {
        const [left,bottom,right,top] = target.bounds;
        void inlineText!.open({ anchor: span, surface: slot.surface, pageNumber: slot.number, run,
          start: offset + start, end: offset + end, block: {
            text: target.block.text,
            start: onPaper(slot,left,top), end: onPaper(slot,right,top), bottom: onPaper(slot,left,bottom),
            edit: replacement => editTextBlock(slot.number,target.block,replacement),
          } });
        return;
      }
      void inlineText!.open({ anchor: span, surface: slot.surface, pageNumber: slot.number, run, start, end });
    }
    viewport.addEventListener('focusin', event => {
      const target = event.target instanceof HTMLElement && event.target.matches(selector) ? event.target : undefined;
      const stage = target?.closest<HTMLElement>('.pdf-stage');
      const slot = slots[Number(stage?.dataset.page) - 1];
      if (target && slot) highlightTextBlock(slot, textTargets.get(target));
    }, { signal });
    viewport.addEventListener('dblclick', event => {
      if (event.button !== 0 || !(event.target instanceof Element)) return;
      const target = event.target.closest<HTMLElement>(selector);
      if (!target) return;
      event.preventDefault();
      activate(target, event);
    }, { signal });
    viewport.addEventListener('keydown', event => {
      if (event.defaultPrevented || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
      const span = event.target instanceof HTMLElement && event.target.matches(selector) ? event.target : undefined;
      if (!span) return;
      if (event.key === 'Enter' || event.key === 'F2') {
        event.preventDefault();
        event.stopPropagation();
        activate(span);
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
  let textDrag: {stage:HTMLElement;pointer:number;x:number;y:number;anchor:TextPoint}|undefined;
  viewport.addEventListener('pointerdown',event=>{
    textDrag=undefined;
    if (event.button!==0 || event.detail>1 || !(event.target instanceof HTMLElement) || viewport.hasAttribute('data-pdf-pan')) return;
    const span=event.target.closest('.pdf-text span');
    const stage=event.target.closest<HTMLElement>('.pdf-stage');
    if (!span || !stage) return;
    const anchor=textPoint(stage,event.clientX,event.clientY,true);
    if(anchor) textDrag={stage,pointer:event.pointerId,x:event.clientX,y:event.clientY,anchor};
  },{signal});
  viewport.addEventListener('pointermove',event=>{
    const drag=textDrag;
    if (!drag || drag.pointer!==event.pointerId || !(event.buttons&1) || !drag.anchor.node.isConnected
      || Math.hypot(event.clientX-drag.x,event.clientY-drag.y)<3) return;
    const end=textPoint(drag.stage,event.clientX,event.clientY,true);
    if (!end) return;
    event.preventDefault();
    window.getSelection()?.setBaseAndExtent(drag.anchor.node,drag.anchor.offset,end.node,end.offset);
  },{signal});
  for (const type of ['pointerup','pointercancel','pointerleave'] as const) viewport.addEventListener(type,()=>{textDrag=undefined},{signal});
  let pointer: { stage: HTMLElement; id: number; x: number; y: number; onText: boolean } | undefined;
  if (options.editing) viewport.addEventListener('pointerdown', event => {
    if (event.button !== 0 || !(event.target instanceof HTMLElement) || event.target.closest('.pdf-popup-note')) return;
    const stage = event.target.closest<HTMLElement>('.pdf-stage');
    if (stage) {
      const slot=slots[Number(stage.dataset.page)-1];
      const onText=event.target.closest('[data-office-pdf-text]') || slot && glyphAt(slot,pointOnPage(slot,event.clientX,event.clientY));
      pointer = { stage, id: event.pointerId, x: event.clientX, y: event.clientY, onText: Boolean(onText) };
    }
  }, { signal });
  if (options.editing) viewport.addEventListener('pointerup', event => {
    if (!(event.target instanceof HTMLElement)) return;
    const stage = event.target.closest<HTMLElement>('.pdf-stage');
    const slot = slots[Number(stage?.dataset.page) - 1];
    const start = pointer?.stage === stage && pointer?.id === event.pointerId ? pointer : undefined;
    pointer = undefined;
    if (!slot || event.target.closest('.pdf-popup-note')) return;
    const point = pointOnPage(slot, event.clientX, event.clientY);
    const chosen = window.getSelection();
    const textRange = chosen && !chosen.isCollapsed && chosen.rangeCount && stage?.contains(chosen.anchorNode) && stage.contains(chosen.focusNode)
      ? chosen.getRangeAt(0) : undefined;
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
    const span = rangeSpan ?? precise ?? (targetSpan && (textRange || !glyphTargets.get(targetSpan)) ? targetSpan : undefined);
    const withinRun = textRange && span?.firstChild && textRange.startContainer === span.firstChild && textRange.endContainer === span.firstChild
      ? { start: textRange.startOffset, end: textRange.endOffset } : undefined;
    const range = textRange?.getBoundingClientRect() ?? span?.getBoundingClientRect();
    const area = start && !start.onText && Math.abs(start.x - event.clientX) > 3 && Math.abs(start.y - event.clientY) > 3;
    const a = area ? pointOnPage(slot, start.x, start.y) : range && pointOnPage(slot, range.left, range.top);
    const b = area ? point : range && pointOnPage(slot, range.right, range.bottom);
    const box = a && b ? { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(a.x - b.x), height: Math.abs(a.y - b.y) } : undefined;
    const quadPoints = area && start ? pointsOfRect(Math.min(start.x, event.clientX), Math.min(start.y, event.clientY), Math.max(start.x, event.clientX), Math.max(start.y, event.clientY))
      : (textRange ? [...textRange.getClientRects()] : range ? [range] : []).filter(rect => rect.width > .25 && rect.height > .25)
        .flatMap(rect => pointsOfRect(rect.left, rect.top, rect.right, rect.bottom));
    function pointsOfRect(left: number, top: number, right: number, bottom: number) {
      return [[left, top], [right, top], [left, bottom], [right, bottom]].flatMap(([x, y]) => {
        const point = pointOnPage(slot!, x!, y!); return [point.x, point.y];
      });
    }
    const content = list(slot.snapshot?.pages)[0];
    let image = span ? undefined : imageAtPoint(slot,content,point);
    const hitAnnotation = area ? undefined : annotationAtPoint(content,point);
    const widget = hitAnnotation?.subtype === 'Widget' ? indexedWidgets.get(stringValue(hitAnnotation.id)) : undefined;
    const annotation = hitAnnotation?.subtype === 'Widget' ? undefined : hitAnnotation;
    let path:Fields|undefined;
    let form:Fields|undefined;
    const graphic = !span && !area && !hitAnnotation ? graphicAboveImage(slot,content,point,image) : undefined;
    if (graphic) {
      if (graphic.formName) form=graphic; else path=graphic;
      image=undefined;
    }
    const available=selectableGraphics(slot,content);
    const overlay=area && a && b ? [onPaper(slot,a.x,a.y),onPaper(slot,b.x,b.y)] : undefined;
    const region=overlay ? [
      Math.min(overlay[0]!.x,overlay[1]!.x)*slot.width, (1-Math.max(overlay[0]!.y,overlay[1]!.y))*slot.height,
      Math.max(overlay[0]!.x,overlay[1]!.x)*slot.width, (1-Math.min(overlay[0]!.y,overlay[1]!.y))*slot.height,
    ] as PdfPickBox : undefined;
    const objectKey=pdfObjectKey('path',path) ?? pdfObjectKey('form',form) ?? pdfObjectKey('image',image);
    const selected=available.find(item=>item.key===objectKey);
    const candidates=region ? containingPdfObjects(available,region) : selected ? [selected] : [];
    const toggled=!span && !hitAnnotation && (event.metaKey || event.ctrlKey);
    const objects=updatePdfObjectSelection(activeGraphics(slot),candidates,toggled);
    if (objects.length) viewport.focus({preventScroll:true});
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
    viewport.querySelector('.pdf-area-selection')?.remove();
    viewport.querySelector('.pdf-selected-annotation')?.remove();
    if (hitAnnotation) highlightAnnotation(slot, hitAnnotation);
    highlightImage(slot,area || widget || annotation ? undefined : image);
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
    const selectedBox = Array.isArray(bounds) && bounds.length === 4 ? { x: bounds[0], y: bounds[1], width: bounds[2] - bounds[0], height: bounds[3] - bounds[1] }
      : box && box.width > 0 && box.height > 0 ? box : undefined;
    options.picked?.({ page: current, point, box: selectedBox, objects,
      ...(quadPoints.length ? { quadPoints, selectedArea: Boolean(area), selectedText: !area && Boolean(textRange) } : {}),
      textRange: withinRun, ...(anchor && focus && !area ? {nativeTextRange:{anchor,focus}} : {}),
      text: span && !area && !widget ? textTargets.get(span) : undefined, image: area || widget ? undefined : image, path, form, annotation,
      field: widget ? { ...widget.field, widget: hitAnnotation } : undefined });
    highlightTextBlock(slot, span && !area && !widget && !textRange ? textTargets.get(span) : undefined);
  }, { signal });

  let thumbnailObserver: IntersectionObserver | undefined;
  const thumbnailQueue = new Map<HTMLElement, Page>();
  let thumbnailBusy = false;
  function pumpThumbnails(): void {
    if (thumbnailBusy || signal.aborted) return;
    const next = thumbnailQueue.entries().next().value;
    if (!next) return;
    const [tile, slot] = next;
    thumbnailQueue.delete(tile);
    thumbnailBusy = true;
    void raster(slot, Math.min(1, 150 / slot.width), signal, false).then(({ canvas }) => {
      tile.replaceChildren(canvas);
      thumbnailObserver?.unobserve(tile);
    }).catch(() => { thumbnailObserver?.unobserve(tile) }).finally(() => { thumbnailBusy = false; pumpThumbnails() });
  }
  function thumbnails(): void {
    const navigation = options.navigation;
    if (!navigation || thumbnailObserver || signal.aborted) return;
    const tiles = new Map<HTMLElement, Page>();
    thumbnailObserver = new IntersectionObserver(entries => {
      for (const entry of entries) {
        const tile = entry.target as HTMLElement;
        if (entry.isIntersecting) thumbnailQueue.set(tile, tiles.get(tile)!);
        else thumbnailQueue.delete(tile);
      }
      pumpThumbnails();
    });
    for (const slot of slots) {
      const tile = element('div', 'office-pdf-thumbnail');
      tile.style.aspectRatio = slot.width + ' / ' + slot.height;
      const thumb = navigationItem(app.tr('page') + ' ' + slot.number, labels.get(slot.number) || String(slot.number), event => {
        if (!options.selectThumbnail?.(slot.number, event)) jump(slot.number);
      }, tile);
      thumb.dataset.officePdfPage = String(slot.number);
      navigation.append(thumb);
      tiles.set(tile, slot);
      thumbnailObserver.observe(tile);
    }
    controls();
  }
  function pump(): void {
    if (!mounted || signal.aborted) return;
    while (queue < 2) {
      const target = [...visible].filter(page => !page.render && page.drawn !== rasterScale(page))
        .sort((left, right) => Math.abs(left.number - current) - Math.abs(right.number - current))[0];
      if (!target) return;
      const controller = new AbortController();
      const scale = rasterScale(target);
      target.render = controller;
      queue++;
      void draw(target, scale, controller.signal).catch(() => {
        if (controller.signal.aborted) return;
        const problem = element('div', 'pdf-page-error muted');
        const retry = button(app.tr('retryDocumentPage'), () => {
          retry.disabled = true;
          target.snapshot = undefined;
          target.drawn = undefined;
          pump();
        });
        problem.append(element('span', '', app.tr('pdfPageUnavailable')), retry);
        target.tiles?.dispose();
        target.tiles=undefined;
        target.surface.replaceChildren(problem);
      }).finally(() => {
        if (!controller.signal.aborted) target.drawn = scale;
        target.render = undefined;
        queue--;
        pump();
      });
    }
  }
  function releasePage(page: Page): void {
    visible.delete(page);
    if (inlineText?.owns(page.surface)) return;
    if (page.surface.querySelector('.pdf-text-block-transform')) clearTextBlockFrame();
    page.render?.abort();
    page.tiles?.dispose();
    page.tiles=undefined;
    page.drawn = undefined;
    page.snapshot = undefined;
    page.surface.replaceChildren();
  }
  const byStage = new Map<Element, Page>(slots.map(page => [page.stage, page]));
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      const page = byStage.get(entry.target)!;
      if (!page.stage.hidden && (paged() || entry.isIntersecting)) visible.add(page);
      else releasePage(page);
    }
    pump();
  }, { root: viewport, rootMargin: '300px 0px' });
  const resizeObserver = new ResizeObserver(() => { if (mounted && !presenting) resize() });
  const placementObserver = new MutationObserver(records => {
    if (!mounted || presenting || !viewport.isConnected) return;
    if (records.some(record => Array.from(record.addedNodes).some(node => node.contains(viewport)))) resize();
  });
  signal.addEventListener('abort', () => {
    cancelAnimationFrame(frame);
    cancelAnimationFrame(scrollFrame);
    observer.disconnect();
    viewport.removeAttribute('data-pdf-pan');
    viewport.removeAttribute('data-pdf-panning');
    viewport.removeAttribute('data-pdf-highlight-fields');
    resizeObserver.disconnect();
    placementObserver.disconnect();
    thumbnailObserver?.disconnect();
    for (const page of visible) {
      page.render?.abort();
      page.tiles?.dispose();
    }
  }, { once: true });
  viewport.addEventListener('scroll', moved, { signal, passive: true });
  document.addEventListener('visibilitychange', syncPlayback, { signal });
  bindPageKeys(viewport, () => current, slots.length, jump, signal, turn);
  arrangePages();
  viewport.append(pages);
  frame = requestAnimationFrame(() => {
    if (signal.aborted) return;
    mounted = true;
    const openTarget = object(snapshot.openDestination);
    if (!options.restore && stored.page === undefined && slots[value(openTarget.pageNumber) - 1]) follow(openTarget, false);
    else resize(readingAnchor());
    resizeObserver.observe(viewport);
    placementObserver.observe(viewport.closest('#docks') ?? document.body, { childList: true, subtree: true });
    for (const slot of slots) observer.observe(slot.stage);
  });
  return {
    jump,
    location,
    thumbnails,
    commitTextEdit: () => inlineText?.commit() ?? Promise.resolve(),
    cancelTextEdit: () => inlineText?.cancel(),
    hasTextEdit: () => inlineText?.hasEdit() === true,
    drawAnnotation,
    showAnnotation,
    showOcrRegion,
    openView: () => ({ pageNumber: current, zoom: zoomPercent() / 100 }),
    annotations(page: number) {
      const slot = slots[clampPage(page) - 1]!;
      const info = list(slot.snapshot?.pages)[0] ?? (slot.number === initial?.pageNumber ? initial : undefined);
      return info ? list(info.annotations) : undefined;
    },
    async image(page: number, print = false, cancellation?: AbortSignal, printComments?: boolean) {
      const slot = slots[clampPage(page) - 1]!;
      const pending = cancellation ? AbortSignal.any([signal, cancellation]) : signal;
      const access = object(snapshot.pdfAccess);
      if (print ? access.print === false : access.copy === false) throw new Error(app.tr('pdfPageUnavailable'));
      const highQuality = print && access.printHigh === true;
      const { canvas } = await raster(slot, pdfImageScale(slot, highQuality), pending, false, print, undefined, printComments);
      return pdfImageBlob(app, canvas);
    },
  };
}
