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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

export type PdfCropBox = [number, number, number, number];
type Point = { x:number; y:number };
const svg = 'http://www.w3.org/2000/svg';
const scopes = ['current','selected','odd','even','all'] as const;
export type PdfCropScope = typeof scopes[number];

export function showPdfPageCrop(options: {
  stage: HTMLElement;
  viewport: HTMLElement;
  bounds: PdfCropBox;
  initial: PdfCropBox;
  unit: number;
  toView: (point:Point) => Point;
  fromView: (x:number,y:number) => Point;
  local: (caption: Caption) => string;
  pages: (scope:PdfCropScope) => number[];
  orientation:(page:number)=>number;
  apply: (pages:number[], crop:PdfCropBox) => Promise<void>;
  signal: AbortSignal;
  closed: () => void;
}) {
  const { stage, viewport, bounds, local, unit } = options;
  const owner = new AbortController();
  const signal = AbortSignal.any([owner.signal,options.signal]);
  const draft = element('div','pdf-page-crop');
  const shade = document.createElementNS(svg,'svg');
  shade.setAttribute('viewBox','0 0 1000 1000');
  shade.setAttribute('preserveAspectRatio','none');
  shade.setAttribute('aria-hidden','true');
  const mask = document.createElementNS(svg,'path');
  mask.setAttribute('fill-rule','evenodd');
  const outline = document.createElementNS(svg,'rect');
  shade.append(mask,outline);
  draft.append(shade);
  let box = options.initial;
  let applying = false;
  let handleDrag: AbortController | undefined;

  const faces = [local(['左','Left']),local(['下','Bottom']),local(['右','Right']),local(['上','Top'])];
  const handles = [[0,1],[1],[2,1],[0],[2],[0,3],[3],[2,3]].map(edges => {
    const name = local(['调整裁剪边界','Resize crop']) + ' · ' + edges.map(edge=>faces[edge]).join(' ');
    const handle = button(name,()=>{},undefined,'pdf-page-crop-handle');
    handle.textContent = '';
    handle.title = name;
    handle.dataset.pdfCropEdges = edges.join(',');
    draft.append(handle);
    handle.addEventListener('pointerdown',event=>resize(event,handle,edges),{signal});
    return { handle, edges };
  });
  const toolbar = element('form','pdf-page-crop-controls');
  toolbar.setAttribute('aria-label',local(['页面裁剪','Page crop']));
  const scope = element('select');
  scope.setAttribute('aria-label',local(['应用范围','Apply to pages']));
  const scopeLabels: Caption[] = [['当前页','Current page'],['选定页','Selected pages'],['奇数页','Odd pages'],['偶数页','Even pages'],['全部页','All pages']];
  for (const [index, value] of scopes.entries()) {
    const option = element('option','',local(itemAt(scopeLabels, index)));
    option.value = value;
    option.disabled = !options.pages(value).length;
    scope.append(option);
  }
  const inputs = faces.map(label => {
    const field = element('label','pdf-page-crop-margin',label);
    const control = element('input');
    control.type = 'number';
    control.min = '0';
    control.step = 'any';
    control.setAttribute('aria-label',label + ' (pt)');
    field.append(control);
    toolbar.append(field);
    control.addEventListener('input',readMargins,{signal});
    control.addEventListener('change',readMargins,{signal});
    return control;
  });
  const status = element('div','pdf-page-crop-status');
  status.setAttribute('role','status');
  const apply = button(local(['应用裁剪','Apply crop']),()=>{},'check');
  apply.type = 'submit';
  toolbar.append(scope,apply,button(local(['取消裁剪','Cancel crop']),()=>owner.abort(),'x'),status);
  draft.append(toolbar);
  stage.append(draft);

  // Keep the form in the page's DOM for keyboard routing, but use the
  // visible reader area. A rotated, fitted sheet can be shorter than the
  // wrapped margins and the crop rectangle together.
  function placeToolbar(): void {
    const view = viewport.getBoundingClientRect();
    const left = view.left + 5, top = view.top + 5;
    const width = viewport.clientWidth - 10, bottom = view.top + viewport.clientHeight - 5;
    if (width <= 0 || top >= bottom) return;
    toolbar.style.maxWidth = width+'px';
    toolbar.style.left = left + (width-toolbar.offsetWidth)/2+'px';
    const occupied = handles.map(({handle})=>handle.getBoundingClientRect())
      .filter(rect=>rect.bottom>top && rect.top<bottom && rect.right>left && rect.left<left+width)
      .sort((a,b)=>a.top-b.top);
    let end = bottom, space = 0, start = top;
    for (const rect of occupied) {
      if (rect.top-start-4 > space) { end=rect.top-4; space=end-start }
      start = Math.max(start, rect.bottom+4);
    }
    if (bottom-start >= space || bottom-start >= toolbar.scrollHeight+2) {
      end = bottom;
      space = bottom-start;
    }
    toolbar.style.maxHeight = Math.max(0,space)+'px';
    toolbar.style.top = end-toolbar.offsetHeight+'px';
  }
  const layout = new ResizeObserver(placeToolbar);
  for (const node of [stage,viewport,toolbar]) layout.observe(node);
  viewport.addEventListener('scroll',placeToolbar,{signal,passive:true});
  signal.addEventListener('abort',()=>layout.disconnect(),{once:true});

  function pages(): number[] { return options.pages(scopes.find(value=>value===scope.value)??'current') }
  function notice(): void {
    const active=pages(),total=active.length;
    const orientations=new Map<number,number>();
    for(const page of active){
      const angle=options.orientation(page);
      orientations.set(angle,(orientations.get(angle)??0)+1);
    }
    status.textContent = total + local([' 页 · 裁剪只改变可见范围，框外内容仍可能保留。移除内容请使用保护工具。',
      ' pages · Cropping changes visibility. Content outside the box may remain. Use protection tools for removal.']);
    const targets = total <= 12 || scope.value === 'selected' ? active.join(', ')
      : active[0]+'–'+active[total-1]+' '+(scope.selectedOptions[0]?.textContent??'');
    status.textContent += local([' 页码 '+targets+'。关闭前可用「撤销」恢复各页原裁剪框。',
      ' Pages '+targets+'. Use Undo before closing to restore each previous crop box.']);
    status.textContent+=' '+[...orientations].map(([a,count])=>a+'° × '+count).join(' · ');
    if (total > 1) status.textContent += ' ' + local(['各页按原裁剪边界的相同比例调整。','Applies the same proportions to each page’s current crop box.']);
  }
  function paint(writeFields: boolean): void {
    const a = options.toView({ x:box[0],y:box[1] });
    const b = options.toView({ x:box[2],y:box[3] });
    const x = 1000*Math.min(a.x,b.x), y = 1000*Math.min(a.y,b.y);
    const width = 1000*Math.abs(a.x-b.x), height = 1000*Math.abs(a.y-b.y);
    mask.setAttribute('d',`M0 0H1000V1000H0Z M${x} ${y}h${width}v${height}h${-width}Z`);
    for (const [key,value] of Object.entries({x,y,width,height})) outline.setAttribute(key,String(value));
    const center = { x:(box[0]+box[2])/2,y:(box[1]+box[3])/2 };
    const viewCenter = options.toView(center);
    for (const { handle, edges } of handles) {
      const point = options.toView({ x:edges.includes(0) ? box[0] : edges.includes(2) ? box[2] : center.x,
        y:edges.includes(1) ? box[1] : edges.includes(3) ? box[3] : center.y });
      handle.style.left = point.x*100+'%';
      handle.style.top = point.y*100+'%';
      const dir = ((Math.round(Math.atan2(point.y-viewCenter.y,point.x-viewCenter.x)*4/Math.PI)%4)+4)%4;
      handle.style.cursor = itemAt(['ew-resize','nwse-resize','ns-resize','nesw-resize'], dir);
    }
    if (writeFields) {
      const values = [box[0]-bounds[0],box[1]-bounds[1],bounds[2]-box[2],bounds[3]-box[3]];
      inputs.forEach((input,index)=>{ input.value = String(Math.round(itemAt(values, index)*unit*100)/100); });
    }
    apply.disabled = applying || !pages().length;
    notice();
    placeToolbar();
  }
  function readMargins(): void {
    const offsets = inputs.map(input=>input.valueAsNumber/unit);
    const valid = offsets.every(offset=>Number.isFinite(offset) && offset>=0)
      && (bounds[2]-bounds[0]-itemAt(offsets, 0)-itemAt(offsets, 2))*unit>=1
      && (bounds[3]-bounds[1]-itemAt(offsets, 1)-itemAt(offsets, 3))*unit>=1;
    if (!valid) {
      apply.disabled = true;
      status.textContent = local(['边距须为非负数，保留区域至少为 1 × 1 pt。','Use nonnegative margins and leave at least 1 × 1 pt.']);
      return;
    }
    box = [bounds[0]+itemAt(offsets, 0),bounds[1]+itemAt(offsets, 1),bounds[2]-itemAt(offsets, 2),bounds[3]-itemAt(offsets, 3)];
    paint(false);
  }
  function resize(event:PointerEvent, handle:HTMLElement, edges:number[]): void {
    if (event.button!==0 || applying || handleDrag) return;
    event.preventDefault();
    event.stopPropagation();
    const start = options.fromView(event.clientX,event.clientY);
    const initial: PdfCropBox = [...box];
    const pointer = event.pointerId;
    const drag = new AbortController();
    handleDrag = drag;
    const dragSignal = AbortSignal.any([signal,drag.signal]);
    let moved = false;
    let frame = 0;
    function update(next:PointerEvent): void {
      const point = options.fromView(next.clientX,next.clientY);
      const delta = [point.x-start.x,point.y-start.y];
      const minimum = 1/unit;
      for (const edge of edges) {
        const low = edge<2 ? itemAt(bounds, edge) : itemAt(box, edge-2)+minimum;
        const high = edge<2 ? itemAt(box, edge+2)-minimum : itemAt(bounds, edge);
        box[edge] = Math.max(low,Math.min(high,itemAt(initial, edge)+itemAt(delta, edge%2)));
      }
      if (frame) cancelAnimationFrame(frame);
      frame = requestAnimationFrame(()=>{ frame=0; paint(true); });
    }
    function cancel(): void {
      box = initial;
      drag.abort();
      paint(true);
    }
    function reached(next:PointerEvent): boolean {
      return Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)>=4;
    }
    window.addEventListener('pointermove',next=>{
      if (next.pointerId!==pointer) return;
      if (!moved) {
        if (!reached(next)) return;
        moved = true;
        handle.setPointerCapture(pointer);
      }
      next.preventDefault();
      update(next);
    },{capture:true,signal:dragSignal});
    window.addEventListener('pointerup',next=>{
      if (next.pointerId!==pointer) return;
      if (moved || reached(next)) update(next);
      drag.abort();
      paint(true);
    },{capture:true,signal:dragSignal});
    handle.addEventListener('lostpointercapture',next=>{
      if (next.pointerId===pointer && !handle.hasPointerCapture(pointer)) cancel();
    },{signal:dragSignal});
    window.addEventListener('pointercancel',next=>{ if (next.pointerId===pointer) cancel() },{capture:true,signal:dragSignal});
    window.addEventListener('blur',cancel,{signal:dragSignal});
    dragSignal.addEventListener('abort',()=>{
      handleDrag = undefined;
      if (frame) cancelAnimationFrame(frame);
      if (handle.hasPointerCapture(pointer)) handle.releasePointerCapture(pointer);
    },{once:true});
  }
  toolbar.addEventListener('submit',event=>{
    event.preventDefault();
    if (apply.disabled) return;
    applying = apply.disabled = true;
    void options.apply(pages(),[...box]).then(()=>owner.abort(), (error: unknown) => {
      if (signal.aborted) return;
      applying = false;
      apply.disabled = false;
      status.textContent = error instanceof Error ? error.message : String(error);
    });
  },{signal});
  scope.addEventListener('change',readMargins,{signal});
  draft.addEventListener('dblclick',event=>{ if (event.target instanceof Element && !event.target.closest('form')) scope.focus() },{signal});
  window.addEventListener('keydown',event=>{
    if (event.key!=='Escape' || event.isComposing || event.target instanceof Element && event.target.closest('dialog[open]')) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    owner.abort();
  },{signal,capture:true});
  signal.addEventListener('abort',()=>{ draft.remove(); options.closed() },{once:true});
  paint(true);
  return { close:()=>owner.abort(), refresh:()=>paint(false) };
}
