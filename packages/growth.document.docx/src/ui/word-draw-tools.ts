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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Point = { x: number; y: number; pressure?: number };
type Stroke = { points: Point[]; path: SVGPathElement; color:string; width:number };
const svg = 'http://www.w3.org/2000/svg';
const paper = { width: 480, height: 220 };

export function wordDrawTool(tools: OfficeTools, afterParagraphId: string, editable: boolean): HTMLElement {
  return tools.action(['插入墨迹', 'Insert ink'], 'pencil', () => draw(tools, afterParagraphId), { disabled: !editable });
}

function draw(tools: OfficeTools, afterParagraphId: string): void {
  const label = (chinese: string, english: string) => tools.label([chinese, english]);
  const title = label('插入墨迹', 'Insert ink');
  const panel = element('dialog', 'word-ink-pad');
  panel.setAttribute('aria-label', title);
  const colors = element('input');
  colors.type = 'color';
  colors.value = '#285686';
  const weight = element('select');
  const thickness = label('笔宽', 'Pen width');
  colors.setAttribute('aria-label', label('画笔颜色', 'Pen color'));
  weight.setAttribute('aria-label', thickness);
  weight.append(...[1, 2, 3, 5, 8].map(value => new Option(`${value} pt`, String(value))));
  weight.value = '2';
  const canvas = document.createElementNS(svg, 'svg');
  canvas.setAttribute('viewBox', `0 0 ${paper.width} ${paper.height}`);
  canvas.setAttribute('width', String(paper.width));
  canvas.setAttribute('height', String(paper.height));
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', label('绘图区', 'Drawing surface'));
  const strokes: Stroke[] = [];
  let active: { id: number; stroke: Stroke } | undefined;
  const settings = element('div', 'word-ink-pad-settings');
  const toolbar = element('div', 'word-ink-pad-actions');
  function synchronize(): void {
    undo.disabled = !strokes.length || Boolean(active);
    insert.disabled = undo.disabled;
    for (const stroke of strokes) {
      stroke.path.setAttribute('stroke', stroke.color);
      stroke.path.setAttribute('stroke-width', String(stroke.width));
    }
  }
  const undo = button(label('撤销上一笔', 'Undo last stroke'), () => {
    strokes.pop()?.path.remove();
    synchronize();
  });
  const insert = button(title, () => {
    if (!strokes.length || active) return;
    let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
    for (const { points } of strokes) for (const point of points) {
      left = Math.min(left, point.x);
      right = Math.max(right, point.x);
      top = Math.min(top, point.y);
      bottom = Math.max(bottom, point.y);
    }
    const size = strokes.reduce((n,stroke)=>Math.max(n,stroke.width),0);
    const inset = Math.max(4, size * 2);
    const brush = (stroke:Stroke) => ({color:stroke.color,width:stroke.width,height:stroke.width,tip:'ellipse'});
    const traces = strokes.map(stroke => ({brush:brush(stroke),
      points: stroke.points.map(point => ({ ...point, x: point.x - left, y: point.y - top })) }));
    panel.close();
    tools.app.act(() => tools.dispatch({ kind: 'word.insertInk', ...(afterParagraphId ? { afterParagraphId } : {}),
      name: label('手绘墨迹', 'Freehand ink'), width: right - left + 2 * inset, height: bottom - top + 2 * inset,
      brush:brush(itemAt(strokes, 0)), traces }));
  });
  const close = button(label('取消', 'Cancel'), () => panel.close());

  function record(event: PointerEvent, stroke: Stroke): void {
    const inverse = canvas.getScreenCTM()?.inverse();
    if (!inverse) return;
    const samples = event.getCoalescedEvents?.();
    for (const sample of samples?.length ? samples : [event]) {
      const mapped = new DOMPoint(sample.clientX, sample.clientY).matrixTransform(inverse);
      const x = Math.min(paper.width, Math.max(0, mapped.x));
      const y = Math.min(paper.height, Math.max(0, mapped.y));
      const previous = stroke.points.at(-1);
      if (previous && Math.hypot(x - previous.x, y - previous.y) < .75) continue;
      stroke.points.push({ x, y, ...(sample.pointerType === 'pen' ? { pressure: sample.pressure } : {}) });
    }
    const [first, ...rest] = stroke.points;
    if (first) stroke.path.setAttribute('d', `M${first.x},${first.y}` +
      (rest.length ? rest.map(point => ` L${point.x},${point.y}`).join('') : ` l0.01,0`));
  }

  canvas.addEventListener('pointerdown', event => {
    if (active || event.button !== 0) return;
    event.preventDefault();
    const path = document.createElementNS(svg, 'path');
    path.setAttribute('fill', 'none');
    path.setAttribute('stroke-linecap', 'round');
    path.setAttribute('stroke-linejoin', 'round');
    const stroke = { points: [], path, color:colors.value, width:Number(weight.value) };
    strokes.push(stroke);
    canvas.append(path);
    active = { id: event.pointerId, stroke };
    canvas.setPointerCapture(event.pointerId);
    record(event, stroke);
    synchronize();
  });
  canvas.addEventListener('pointermove', event => {
    if (active?.id === event.pointerId) record(event, active.stroke);
  });
  function end(event: PointerEvent, keep: boolean): void {
    if (active?.id !== event.pointerId) return;
    const { stroke } = active;
    active = undefined;
    if (keep) record(event, stroke);
    if (!keep || !stroke.points.length) strokes.pop()?.path.remove();
    synchronize();
  }
  canvas.addEventListener('pointerup', event => end(event, true));
  canvas.addEventListener('pointercancel', event => end(event, false));
  canvas.addEventListener('lostpointercapture', event => end(event, false));
  colors.addEventListener('input', synchronize);
  weight.addEventListener('change', synchronize);
  settings.append(colors, weight);
  toolbar.append(undo, close, insert);
  panel.append(element('strong', '', title), settings, canvas, toolbar);
  synchronize();
  panel.addEventListener('close', () => panel.remove(), { once: true });
  tools.app.popups.closeAll();
  document.body.append(panel);
  panel.showModal();
  colors.focus();
}

// Work in the page's own point coordinates, independent of zoom and scroll.
export function bindWordPen(root:HTMLElement,ribbon:HTMLElement,signal:AbortSignal,editable:()=>boolean,
  exit:()=>void,submit:(command:Record<string,unknown>)=>void){
  let active=false,color='#285686',size=2;
  let stroke:{svg:SVGSVGElement;line:SVGPolylineElement;points:Point[];id:number;paragraph:string;width:number;height:number}|undefined;
  function discard(){
    if(!stroke)return;
    const previous=stroke;stroke=undefined;previous.svg.remove();
    if(root.hasPointerCapture(previous.id))root.releasePointerCapture(previous.id);
  }
  function toggle(on:boolean){
    discard();active=on&&editable();
    root.toggleAttribute('data-word-pen',active);
    ribbon.querySelector('[data-word-pen-switch]')?.setAttribute('aria-pressed',String(active));
  }
  const isDrawTab = (event: CustomEvent<unknown>) => event.detail==='draw';
  ribbon.addEventListener('word-tab-change',e=>toggle(e instanceof CustomEvent && isDrawTab(e)),{signal});
  window.addEventListener('keydown',e=>{
    if(!active||e.key!=='Escape'||document.querySelector('dialog[open],.form-popover'))return;
    e.stopImmediatePropagation();e.preventDefault();toggle(false);exit();
  },{capture:true,signal});
  signal.addEventListener('abort',discard,{once:true});
  function add(e:PointerEvent){
    if(!stroke||e.pointerId!==stroke.id)return;
    e.stopImmediatePropagation();e.preventDefault();
    const transform=stroke.svg.getScreenCTM()?.inverse();
    if(!transform)return;
    const pt=new DOMPoint(e.clientX,e.clientY).matrixTransform(transform);
    const x=Math.min(stroke.width,Math.max(0,pt.x)),y=Math.min(stroke.height,Math.max(0,pt.y));
    const prev=stroke.points.at(-1);
    if(prev&&Math.hypot(prev.x-x,prev.y-y)<.4)return;
    const sample=stroke.svg.createSVGPoint();sample.x=x;sample.y=y;
    stroke.points.push({x,y});stroke.line.points.appendItem(sample);
  }
  window.addEventListener('pointerdown',e=>{
    if(!active||!editable()||e.button||stroke||!(e.target instanceof Element))return;
    const paper=e.target.closest<HTMLElement>('.office-page');
    if(!paper||!root.contains(paper))return;
    const candidates=[...paper.querySelectorAll<HTMLElement>('p[data-paragraph]')].filter(node=>
      !node.closest('td,.word-page-story,.word-page-notes,.word-text-box,[data-word-repeated-header]'));
    const distance=(p:HTMLElement)=>Math.abs(p.getBoundingClientRect().top-e.clientY);
    const paragraph=candidates.sort((a,b)=>distance(a)-distance(b))[0]?.dataset.paragraph;
    if(!paragraph)return;
    const layer=document.createElementNS(svg,'svg'),line=document.createElementNS(svg,'polyline');
    const width=paper.offsetWidth*.75,height=paper.offsetHeight*.75;
    layer.setAttribute('viewBox','0 0 '+width+' '+height);
    layer.setAttribute('preserveAspectRatio','none');layer.classList.add('word-live-ink');
    line.setAttribute('stroke',color);line.setAttribute('stroke-width',String(size));
    line.setAttribute('fill','none');line.setAttribute('stroke-linecap','round');line.setAttribute('stroke-linejoin','round');
    layer.append(line);paper.append(layer);
    stroke={svg:layer,line,points:[],id:e.pointerId,paragraph,width,height};
    root.setPointerCapture(e.pointerId);add(e);
  },{capture:true,signal});
  window.addEventListener('pointermove',add,{capture:true,signal});
  window.addEventListener('pointerup',e=>{
    if(!stroke||stroke.id!==e.pointerId)return;
    add(e);const {points,paragraph}=stroke;discard();
    if(points.length<2||!editable())return;
    const xs=points.map(p=>p.x),ys=points.map(p=>p.y);
    const x=Math.min(...xs),y=Math.min(...ys),inset=Math.max(4,size*2);
    submit({kind:'word.insertInk',afterParagraphId:paragraph,placement:'floating',
      horizontalOffset:Math.max(0,x-inset),verticalOffset:Math.max(0,y-inset),
      width:Math.max(...xs)-x+2*inset,height:Math.max(...ys)-y+2*inset,
      brush:{color,width:size,height:size,tip:'ellipse'},traces:[{points:points.map(p=>({x:p.x-x,y:p.y-y}))}]});
  },{capture:true,signal});
  for(const name of ['pointercancel','lostpointercapture'])root.addEventListener(name,discard,{signal});
  return {stop:()=>toggle(false),controls(tools:OfficeTools,locked:boolean){
    const pen=tools.action(['画笔','Pen'],'pencil',()=>toggle(!active),{disabled:locked,pressed:active});
    pen.dataset.wordPenSwitch='';
    const tint=element('input');tint.type='color';tint.value=color;tint.disabled=locked;
    tint.setAttribute('aria-label',tools.label(['画笔颜色','Pen color']));tint.oninput=()=>{color=tint.value;toggle(true)};
    const width=tools.select(['笔宽','Pen width'],String(size),[1,2,3,4,6,8].map(n=>[String(n),[n+' 磅',n+' pt']]),
      locked?undefined:value=>{size=Number(value);toggle(true)});
    return [pen,tint,width];
  }};
}
