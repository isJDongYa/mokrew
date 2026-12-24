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
import { finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { itemAt } from '@mokrew/contracts/field-values';
import { isSheetRecord, recordsOf, textFields, numericFields, booleanFields, optionalText } from './sheet-inputs.js';
import { intersectsSheetMerge, sheetColumn } from '@mokrew/document/sheet-layout';
import type { SheetMerge } from '@mokrew/document/sheet-layout';
import { bindPageKeys, createPageControls, pageMode, pageNumber } from '@mokrew/document/ui/document-pages';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { paintWorksheetPicture,paintWorksheetShape,worksheetGroupPicture,worksheetMemberImages } from './sheet-drawing-source.js';
import { renderOfficeChart } from './sheet-chart-render.js';
import { applySheetCell } from './sheet-cell.js';
import type { Cell, SheetRows } from './sheet-cell.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { sheetTextCanOverflow, sheetTextFamily } from '@mokrew/xlsx-shared/text-layout';

export type PrintRuns = Record<'left' | 'center' | 'right', { text?: string; name?: string; points?: number; color?: string;
  image?: { resourceId: string; width?: number; height?: number };
  bold?: boolean; italic?: boolean; underline?: string; strikethrough?: boolean; script?: string }[]>;

type PrintPage = {
  endNotes?:string;
  displayNotes?:{ref:string;text:string;author?:string;x:number;y:number;width:number;height:number}[];
  index: number; count: number; number: number; width: number; height: number; scale: number;
  objects?:Array<{id:string;name?:string;resourceId?:string;tree?:Record<string,unknown>;chart?:Record<string,unknown>;
    crop?:unknown;left:number;top:number;width:number;height:number;sourceWidth:number;sourceHeight:number;clipX:number;clipY:number}>;
  gridStart?: { row: number; column: number };
  gridEnd?: { row: number; column: number };
  rows: { index: number; size: number }[]; columns: { index: number; size: number }[]; cells: SheetRows;
  merges?: SheetMerge[]; mergeAnchors?: Cell[];
  padding: { left: number; right: number; top: number; bottom: number; header: number; footer: number };
  headings: boolean; gridLines: boolean; monochrome: boolean; header: string; footer: string;
  headerSections?: PrintRuns; footerSections?: PrintRuns;
  horizontalCentered: boolean; verticalCentered: boolean; rightToLeft?: boolean;
};
type Read = (page: number, signal: AbortSignal, reference?: string) => Promise<Record<string, unknown>>;

const headingRuns = list(shape<PrintRuns['left'][number]>({
  text: optional(text), name: optional(text), points: optional(finite), color: optional(text),
  image: optional(shape({resourceId: text, width: optional(finite), height: optional(finite)})),
  bold: optional(flag), italic: optional(flag), underline: optional(text), strikethrough: optional(flag), script: optional(text),
}));
const printRuns = shape<PrintRuns>({left:headingRuns, center:headingRuns, right:headingRuns});
const isPrintRuns = optional(printRuns);
export const readPrintRuns = reader(printRuns, 'print headings');

function printCell(cell: Record<string,unknown>) {
  return typeof cell.ref === 'string' && numericFields(cell,'row','column')
    && (cell.cellImage === undefined || isSheetRecord(cell.cellImage) && typeof cell.cellImage.resourceId === 'string');
}

export function isSheetPaper(value: unknown): value is PrintPage {
  if (!isSheetRecord(value)) return false;
  const axis = (input: unknown) => recordsOf(input, entry => numericFields(entry,'index','size'));
  const corner = (input: unknown) => input === undefined || isSheetRecord(input) && numericFields(input,'row','column');
  return numericFields(value,'index','count','number','width','height','scale')
    && textFields(value,'header','footer') && optionalText(value.endNotes)
    && booleanFields(value,'headings','gridLines','monochrome','horizontalCentered','verticalCentered')
    && corner(value.gridStart) && corner(value.gridEnd) && axis(value.rows) && axis(value.columns)
    && isSheetRecord(value.padding) && numericFields(value.padding,'left','right','top','bottom','header','footer')
    && isPrintRuns(value.headerSections) && isPrintRuns(value.footerSections)
    && (value.displayNotes === undefined || recordsOf(value.displayNotes, note =>
      textFields(note,'ref','text') && numericFields(note,'x','y','width','height')))
    && (value.objects === undefined || recordsOf(value.objects, entry =>
      typeof entry.id === 'string' && numericFields(entry,'left','top','width','height','sourceWidth','sourceHeight','clipX','clipY')))
    && (value.merges === undefined || recordsOf(value.merges, merge =>
      numericFields(merge,'startRow','startColumn','endRow','endColumn')))
    && (value.mergeAnchors === undefined || recordsOf(value.mergeAnchors,printCell))
    && recordsOf(value.cells, row => typeof row.index === 'number' && recordsOf(row.cells,printCell));
}

export function sheetPaper(value: unknown) {
  if (!isSheetPaper(value)) throw new Error('Invalid worksheet print page');
  return value;
}

export async function resolveSheetPaper(page: PrintPage, pictureUrl: (resource: string) => Promise<string>): Promise<HTMLElement> {
  const images = new Set([...Object.values(page.headerSections ?? {}), ...Object.values(page.footerSections ?? {})]
    .flat().flatMap(run => run.image ? [run.image.resourceId] : []));
  for(const item of page.objects??[]) {
    if(item.resourceId)images.add(item.resourceId);
    if(item.tree)for(const id of worksheetMemberImages(item.tree))images.add(id);
  }
  const cells = [...page.cells.flatMap(row => row.cells), ...(page.mergeAnchors ?? [])];
  for (const cell of cells) if (cell.cellImage) images.add(cell.cellImage.resourceId);
  const assets = new Map(await Promise.all([...images].map(async id => [id, await pictureUrl(id).catch(() => '')] as const)));
  return renderSheetPaper(page, assets);
}

export function renderSheetPaper(page: PrintPage, assets: ReadonlyMap<string, string> = new Map<string, string>()): HTMLElement {
  const surface = element('div', 'sheet-paper-surface');
  surface.style.width = page.width + 'px';
  surface.style.height = page.height + 'px';
  const content = element('div', 'sheet-paper-content');
  content.dir = page.rightToLeft ? 'rtl' : 'ltr';
  for (const side of ['top', 'bottom', 'left', 'right'] as const) content.style[side] = page.padding[side] + 'px';
  if (page.horizontalCentered) content.style.justifyContent = 'center';
  if (page.verticalCentered) content.style.alignItems = 'center';
  const table = element('table', 'grid-table sheet-paper-grid');
  table.dataset.lines = String(page.gridLines);
  const widths = element('colgroup');
  if (page.headings) {
    const column = element('col');
    column.style.width = '38px';
    widths.append(column);
  }
  for (const item of page.columns) {
    const column = element('col');
    column.style.width = item.size + 'px';
    widths.append(column);
  }
  table.style.width = page.columns.reduce((width, item) => width + item.size, page.headings ? 38 : 0) + 'px';
  table.append(widths);
  if (page.headings) {
    const headings = element('thead');
    const row = element('tr');
    row.append(element('th'), ...page.columns.map(item => element('th', '', sheetColumn(item.index))));
    headings.append(row);
    table.append(headings);
  }
  const body = element('tbody');
  const data = new Map(page.cells.flatMap(row => row.cells.map(cell => [cell.ref, cell] as const)));
  for (const anchor of page.mergeAnchors ?? []) data.set(anchor.ref, anchor);
  const merges = (page.merges ?? []).map(merge => ({
    merge, rows: page.rows.filter(item => item.index >= merge.startRow && item.index <= merge.endRow),
    columns: page.columns.filter(item => item.index >= merge.startColumn && item.index <= merge.endColumn),
  }));
  for (const item of page.rows) {
    const row = element('tr');
    row.style.height = item.size + 'px';
    if (page.headings) row.append(element('th', '', String(item.index)));
    for (const [position,column] of page.columns.entries()) {
      const portion = merges.find(({ merge }) => intersectsSheetMerge(merge, item.index, column.index, item.index, column.index));
      if (portion && (portion.rows[0]?.index !== item.index || portion.columns[0]?.index !== column.index)) continue;
      const cell = element('td');
      const anchor = portion?.merge;
      cell.title = sheetColumn(anchor?.startColumn ?? column.index) + (anchor?.startRow ?? item.index);
      if (portion) { cell.rowSpan = portion.rows.length; cell.colSpan = portion.columns.length }
      const model = data.get(cell.title);
      applySheetCell(cell, model, {
        width: portion?.columns.reduce((width, column) => width + column.size, 0) ?? column.size,
        height: portion?.rows.reduce((height, row) => height + row.size, 0) ?? item.size,
      }, page.scale);
      // Paper cells are clipped separately. Let overflowing labels use only the
      // blank columns on this page, stopping at the first occupied or merged cell.
      if(!portion && model?.occupied && model.style?.horizontalMode!=='fill' && !model.cellImage &&
          !model.conditionalFormatting?.visuals?.length && sheetTextCanOverflow(model)){
        const holder=cell.querySelector<HTMLElement>('.worksheet-cell-content');
        const text=holder?.querySelector<HTMLElement>('.worksheet-cell-text');
        if(holder && text){
          const width=parseFloat(text.style.width)*page.scale;
          const origin=parseFloat(text.style.left)+(parseFloat(text.style.width)-width)/2;
          const room=(step:number,needed:number)=>{
            let span=0;
            for(let i=position+step;span<needed && i>=0 && i<page.columns.length;i+=step){
              const next=itemAt(page.columns, i);
              const neighbor=data.get(sheetColumn(next.index)+item.index);
              if(neighbor?.occupied || neighbor?.cellImage || merges.some(({merge})=>
                intersectsSheetMerge(merge,item.index,next.index,item.index,next.index)))break;
              span+=next.size;
            }
            return span;
          };
          const left=room(page.rightToLeft?1:-1,-origin);
          const right=room(page.rightToLeft?-1:1,origin+width-column.size);
          if(left || right){
            cell.style.overflow='visible';
            Object.assign(holder.style,{left:-left+'px',right:-right+'px',zIndex:'1'});
            text.style.left=parseFloat(text.style.left)+left+'px';
            // Keep any overhang beneath floating objects drawn above the grid.
            table.style.isolation='isolate';
          }
        }
      }
      const asset = model?.cellImage && assets.get(model.cellImage.resourceId);
      if (asset && model?.cellImage) {
        const picture = element('img', 'worksheet-cell-image');
        picture.src = asset;
        picture.alt = model.cellImage.alt ?? '';
        if (model.cellImage.displayMode!==undefined) picture.style.objectFit = model.cellImage.displayMode===0 ? 'none' : 'scale-down';
        cell.querySelector('.worksheet-cell-content')?.replaceChildren(picture);
      }
      row.append(cell);
    }
    body.append(row);
  }
  table.append(body);
  if (page.endNotes !== undefined) {
    const notes=element('div','',page.endNotes);
    Object.assign(notes.style,{whiteSpace:'pre',font:'12px/18px monospace',color:'#111'});
    content.append(notes);
  } else if (!page.objects?.length && !page.displayNotes?.length) content.append(table);
  else {
    const grid=element('div');
    Object.assign(grid.style,{position:'relative',flex:'none'});
    grid.append(table);
    for(const item of page.objects ?? []){
      const clip=element('div');
      clip.dataset.drawingId=item.id;
      Object.assign(clip.style,{position:'absolute',overflow:'hidden',pointerEvents:'none',
        left:(item.left+(page.headings&&!page.rightToLeft?38:0))+'px',top:(item.top+(page.headings?20:0))+'px',
        width:item.width+'px',height:item.height+'px'});
      const frame=element('div');
      Object.assign(frame.style,{position:'absolute',left:-item.clipX+'px',top:-item.clipY+'px',
        width:item.sourceWidth+'px',height:item.sourceHeight+'px'});
      const url=item.resourceId&&assets.get(item.resourceId);
      if(item.chart){
        const canvas=renderOfficeChart(item.chart);
        Object.assign(canvas.style,{width:'100%',height:'100%'});
        frame.append(canvas);
      }else if(url){
        const image=element('img');
        image.src=url;
        image.alt=item.name??'';
        Object.assign(image.style,{width:'100%',height:'100%',position:'absolute',objectFit:'fill'});
        frame.append(paintWorksheetPicture(item,image));
      }else if(item.tree){
        frame.append(paintWorksheetShape(item.tree,undefined,{width:item.sourceWidth,height:item.sourceHeight},worksheetGroupPicture(assets)));
      }else{
        frame.textContent=item.name??item.id;
        frame.style.border='1px dashed currentColor';
      }
      clip.append(frame);
      grid.append(clip);
    }
    for(const note of page.displayNotes ?? []) {
      const box=element('div','',[note.author,note.text].filter(Boolean).join('\n'));
      box.dataset.noteRef=note.ref;
      Object.assign(box.style,{position:'absolute',overflow:'hidden',whiteSpace:'pre-wrap',overflowWrap:'anywhere',
        boxSizing:'border-box',padding:4*page.scale+'px',background:'#fff7bf',border:'1px solid #888',color:'#222',
        fontSize:12*page.scale+'px',insetInlineStart:(note.x+(page.headings?38:0))+'px',
        top:(note.y+(page.headings?20:0))+'px',width:note.width+'px',height:note.height+'px'});
      grid.append(box);
    }
    content.append(grid);
  }
  surface.append(content);
  if (page.header || Object.values(page.headerSections ?? {}).some(runs => runs.length)) {
    const header = printHeading(page.header, page.headerSections, 'header', page, assets);
    header.style.top = page.padding.header + 'px';
    surface.append(header);
  }
  if (page.footer || Object.values(page.footerSections ?? {}).some(runs => runs.length)) {
    const footer = printHeading(page.footer, page.footerSections, 'footer', page, assets);
    footer.style.bottom = page.padding.footer + 'px';
    surface.append(footer);
  }
  if (page.monochrome) {
    surface.dataset.monochrome = 'true';
    applyPrintGrayscale(surface);
    for (const image of surface.querySelectorAll('img')) image.style.filter = 'grayscale(1)';
  }
  return surface;
}

function applyPrintGrayscale(surface: HTMLElement) {
  const colors = /#[\da-f]{8}\b|#[\da-f]{6}\b|#[\da-f]{3}\b|rgba?\(\s*(\d+)[, ]+\s*(\d+)[, ]+\s*(\d+)(?:\s*[,/]\s*([\d.]+))?\s*\)/giu;
  const grayscale = (value: string): string => value.replace(colors, (match, first: string, second: string, third: string, opacity: string | undefined) => {
    let channels = [Number(first), Number(second), Number(third)];
    let alpha = opacity === undefined ? 1 : Number(opacity);
    if (match.startsWith('#')) {
      const hex = match.length === 4 ? match.slice(1).replace(/./gu, character => character.repeat(2)) : match.slice(1);
      channels = [0,2,4].map(offset => Number.parseInt(hex.slice(offset, offset + 2), 16));
      if (hex.length === 8) alpha = Number.parseInt(hex.slice(6), 16) / 255;
    }
    const gray = Math.round(itemAt(channels, 0) * .2126 + itemAt(channels, 1) * .7152 + itemAt(channels, 2) * .0722);
    return alpha < 1 ? `rgba(${gray}, ${gray}, ${gray}, ${alpha})` : `rgb(${gray}, ${gray}, ${gray})`;
  });
  for (const node of surface.querySelectorAll<HTMLElement | SVGElement>('[style], [stroke], [fill]')) {
    for (const property of Array.from(node.style).filter(name => /^(--worksheet-icon-color|color|background(?:-.+)?|border(?:-.+)?)$/u.test(name))) {
      const value = node.style.getPropertyValue(property);
      const tile = /^url\("data:image\/svg\+xml,(.+)"\)$/u.exec(value);
      const mono = tile ? `url("data:image/svg+xml,${encodeURIComponent(grayscale(decodeURIComponent(itemAt(tile,1))))}")` : grayscale(value);
      if (mono !== value) node.style.setProperty(property, mono);
    }
    for (const attribute of ['stroke', 'fill']) {
      const value = node.getAttribute(attribute);
      if (value) node.setAttribute(attribute, grayscale(value));
    }
  }
}

export function printHeading(fallback: string, sections: PrintRuns | undefined, type: 'header' | 'footer', page: {padding:{left:number;right:number}}, assets: ReadonlyMap<string, string>) {
  const heading = element('div', 'sheet-paper-heading');
  heading.dataset.sheetPaperHeading = type;
  heading.style.left = page.padding.left + 'px';
  heading.style.right = page.padding.right + 'px';
  if (!sections || !Object.values(sections).some(runs => runs.length)) {
    heading.textContent = fallback;
    return heading;
  }
  for (const position of ['left', 'center', 'right'] as const) {
    const zone = element('div', 'sheet-paper-heading-zone');
    zone.dataset.section = position;
    zone.style.textAlign = position;
    for (const run of sections[position]) {
      const uri = run.image && assets.get(run.image.resourceId);
      if (run.image && uri) {
        const img = element('img', 'sheet-paper-heading-image');
        img.src = uri;
        img.alt = '';
        if (run.image.width) img.style.width = run.image.width + 'px';
        if (run.image.height) img.style.height = run.image.height + 'px';
        zone.append(img);
        continue;
      }
      const span = element('span', '', run.text);
      if (run.name) span.style.fontFamily = sheetTextFamily(run.name);
      if (run.points) span.style.fontSize = run.points + 'pt';
      if (run.color) span.style.color = run.color;
      if (run.bold) span.style.fontWeight = 'bold';
      if (run.italic) span.style.fontStyle = 'italic';
      span.style.textDecorationLine = [run.underline ? 'underline' : '', run.strikethrough ? 'line-through' : ''].filter(Boolean).join(' ');
      if (run.underline === 'double') span.style.textDecorationStyle = 'double';
      if (run.script) span.style.verticalAlign = run.script === 'superscript' ? 'super' : 'sub';
      zone.append(span);
    }
    heading.append(zone);
  }
  return heading;
}

export async function mountSheetPrint(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement, storage: string,
  signal: AbortSignal, read: Read, pictureUrl: (resource: string) => Promise<string>, locate: (reference: string) => void,
  reference?: string): Promise<void> {
  const key = storage + ':mode';
  const fitKey = storage + ':fit';
  let mode = pageMode(key);
  let fit = localStorage.getItem(fitKey) === 'page' ? 'page' : 'width';
  const initial = sheetPaper(await read(Number(localStorage.getItem(storage + ':page')) || 1, signal, reference));
  signal.throwIfAborted();
  let current = pageNumber(initial.index, initial.count);
  let scale = 1;
  let stride = 1;
  const track = element('div', 'sheet-print-track');
  const active = new Map<number, { slot: HTMLElement; controller: AbortController }>();
  const controls = createPageControls(app, initial.count, jump, next => {
    if (mode === next) return;
    mode = next;
    localStorage.setItem(key, mode);
    resize();
  });
  const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const widthFit = button(label('适合宽度', 'Fit width'), () => changeFit('width'), 'move-horizontal');
  const pageFit = button(label('适合整页', 'Fit page'), () => changeFit('page'), 'maximize');
  const grid = button(label('定位到该页网格', 'Go to this page in the grid'), () => {
    const reference = active.get(current)?.slot.dataset.cell;
    if (reference) locate(reference);
  }, 'locate-fixed');
  const fits = element('div', 'page-mode-controls');
  const percent = input(label('预览比例','Preview zoom'));
  percent.className='sheet-print-zoom';
  let custom:number|undefined;
  percent.onchange=()=>{
    const value=Number(percent.value.replace('%',''));
    if (Number.isFinite(value)&&value>0)custom=Math.min(4,Math.max(.1,value/100));
    resize();
  };
  percent.onkeydown=event=>{if(event.key==='Enter')percent.blur()};
  fits.append(widthFit, pageFit,percent);
  controls.bar.append(fits, grid);
  toolbar.replaceChildren(controls.bar);
  viewport.append(track);

  function changeFit(value: 'width' | 'page') {
    custom=undefined;
    fit = value;
    localStorage.setItem(fitKey, value);
    resize();
  }

  function add(index: number): void {
    const slot = element('div', 'sheet-paper');
    slot.dataset.documentPage = String(index);
    track.append(slot);
    const controller = new AbortController();
    active.set(index, { slot, controller });
    function load(): void {
      slot.replaceChildren();
      const data = index === initial.index ? Promise.resolve(initial) : read(index, controller.signal).then(sheetPaper);
      void data.then(async value => {
        if (controller.signal.aborted) return;
        const paper = await resolveSheetPaper(value, pictureUrl);
        if (controller.signal.aborted) return;
        slot.replaceChildren(paper);
        const first = value.gridStart;
        if (first) slot.dataset.cell = sheetColumn(first.column) + first.row;
        if (index === current) grid.disabled = !slot.dataset.cell;
      }).catch(() => {
        if (!controller.signal.aborted) slot.replaceChildren(button(app.tr('retryDocumentPage'), load));
      });
    }
    load();
  }
  function draw(): void {
    const dense = stride < initial.height * scale;
    const low = mode === 'single' || dense ? current : Math.max(1, current - 1);
    const high = mode === 'single' || dense ? current : Math.min(initial.count, current + 1 + Math.ceil(viewport.clientHeight / stride));
    for (const [index, entry] of active) if (index < low || index > high) {
      entry.controller.abort();
      entry.slot.remove();
      active.delete(index);
    }
    for (let index = low; index <= high; index++) {
      if (!active.has(index)) add(index);
      const slot = active.get(index)?.slot;
      if (!slot) continue;
      slot.style.width = initial.width * scale + 'px';
      slot.style.height = initial.height * scale + 'px';
      slot.style.top = (mode === 'single' ? 8 : (index - 1) * stride + 8) + 'px';
      slot.style.setProperty('--sheet-paper-scale', String(scale));
    }
    grid.disabled = !active.get(current)?.slot.dataset.cell;
    controls.update(current, mode);
    localStorage.setItem(storage + ':page', String(current));
  }
  function jump(number: number): void {
    current = pageNumber(number, initial.count);
    viewport.scrollTop = mode === 'single' ? 0 : (current - 1) * stride;
    draw();
  }
  function resize(): void {
    const widthScale = Math.max(1, viewport.clientWidth - 24) / initial.width;
    const heightScale = Math.max(1, viewport.clientHeight - 20) / initial.height;
    scale = custom ?? Math.min(1, widthScale, fit === 'page' ? heightScale : 1);
    percent.value=Math.round(scale*100)+'%';
    widthFit.setAttribute('aria-pressed', String(!custom && fit === 'width'));
    pageFit.setAttribute('aria-pressed', String(!custom && fit === 'page'));
    const height = initial.height * scale;
    stride = Math.min(height + 12, 16_000_000 / Math.max(1, initial.count));
    track.style.height = (mode === 'single' ? height + 16 : stride * (initial.count - 1) + height + 16) + 'px';
    jump(current);
  }
  viewport.addEventListener('scroll', () => {
    if (mode === 'single') return;
    const last = viewport.scrollHeight > viewport.clientHeight && viewport.scrollTop + viewport.clientHeight >= viewport.scrollHeight - 1;
    const next = last ? initial.count : pageNumber(Math.floor((viewport.scrollTop + 4) / stride) + 1, initial.count);
    if (next !== current) { current = next; draw() }
  }, { signal, passive: true });
  bindPageKeys(viewport, () => current, initial.count, jump, signal);
  const observer = new ResizeObserver(resize);
  observer.observe(viewport);
  signal.addEventListener('abort', () => {
    observer.disconnect();
    for (const entry of active.values()) entry.controller.abort();
  }, { once: true });
  resize();
}
