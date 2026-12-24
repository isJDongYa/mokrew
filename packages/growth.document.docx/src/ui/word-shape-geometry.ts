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
import { docxParagraphGap, docxParagraphLeading, docxLineRules } from '@mokrew/docx-shared/reflow';
import { isWordGeometry } from './word-geometry-input.js';
import { element } from '@mokrew/workbench/ui/elements';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { mountWordPathPoints, type WordPathPoint } from './word-path-points.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { lineMarker, svg } from '@mokrew/document/ui/office-svg';
import { rememberWordShape } from './word-shape-connections.js';
import { mountWordDrawingControls, type WordDrawingControls } from './word-picture.js';

const svgNamespace = 'http://www.w3.org/2000/svg';
const fillShades: Record<string, [string, number]> = {
  lighten:['white',40], lightenLess:['white',20], darken:['black',40], darkenLess:['black',20],
};

export function wordShapeOutline(source: Fields): SVGSVGElement | undefined {
  const model = object(source.geometryDetail);
  const view = object(model.view);
  const paths = records(model.paths);
  const width = numeric(view.width), height = numeric(view.height);
  if (!(width > 0 && height > 0 && paths.length)) return;
  const vector = document.createElementNS(svgNamespace, 'svg');
  vector.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  vector.setAttribute('preserveAspectRatio','none');
  vector.setAttribute('aria-hidden','true');
  vector.classList.add('word-native-shape-outline');
  if(numeric(source.themeEffectIndex)>0)vector.dataset.wordThemeEffect=stringValue(source.themeEffectIndex);
  const shadow=object(source.outerShadow);
  const ink=stringValue(shadow.color);
  if(/^#(?:[\da-f]{6}|[\da-f]{8})$/iu.test(ink)||/^[a-z]+$/iu.test(ink)) {
    const distance=Math.min(numeric(shadow.distance)/12700,720);
    const blur=Math.min(numeric(shadow.blur)/25400,96);
    const angle=numeric(shadow.direction)*Math.PI/10800000;
    const x=distance*Math.cos(angle),y=distance*Math.sin(angle);
    vector.style.filter='drop-shadow('+x+'pt '+y+'pt '+blur+'pt '+ink+')';
  }
  const fill = stringValue(source.fill) || '#4472c4';
  const stroke = stringValue(source.stroke) || '#344d6a';
  const defs=svg('defs');
  const head=lineMarker(defs,object(source.headEnd),stroke);
  const tail=lineMarker(defs,object(source.tailEnd),stroke);
  if(head||tail)vector.append(defs);
  const thickness = (numeric(source.strokeWidth) || 9_525).toString();
  for (const command of paths) {
    const outline = document.createElementNS(svgNamespace,'path');
    outline.setAttribute('d', stringValue(command.d));
    const mode = stringValue(command.fill);
    const shade = fillShades[mode];
    outline.style.fill = mode === 'none' || fill === 'transparent' ? 'none' : shade
      ? 'color-mix(in srgb, ' + fill + ', ' + shade[0] + ' ' + shade[1] + '%)' : fill;
    if (command.stroke !== false && stroke !== 'transparent') {
      outline.style.stroke = stroke;
      if(head)outline.setAttribute('marker-start',head);
      if(tail)outline.setAttribute('marker-end',tail);
      outline.setAttribute('stroke-width',thickness);
    }
    vector.append(outline);
  }
  return vector;
}

export function wordShapePreview(host:HTMLElement,preset:string,signal:AbortSignal,tail?:string){
  let paint:((w:number,h:number)=>void)|undefined;
  let width=0,height=0;
  void import('@mokrew/document/drawing/shape-geometry-core').then(({resolveDrawingShapeGeometry})=>{
    if(signal.aborted)return;
    paint=(w,h)=>{
      const detail=resolveDrawingShapeGeometry({kind:'preset',preset,adjustments:[]},Math.round(w*12700),Math.round(h*12700));
      if(!('paths' in detail))return;
      const graph=wordShapeOutline({geometryDetail:detail,tailEnd:{type:tail},strokeWidth:12700,stroke:'currentColor',fill:'var(--word-selection-fill)'});
      if(graph)host.replaceChildren(graph);
    };
    if(width&&height)paint(width,height);
  });
  return (w:number,h:number)=>{
    if(w===width&&h===height)return;
    width=w;height=h;paint?.(w,h);
  };
}

export function appendWordShapeCaption(frame:HTMLElement,drawing:Fields) {
  const model=object(drawing.geometryDetail);
  const label=object(drawing.shapeLabel);
  if(label.text){
    const bounds=object(model.textBounds),view=object(model.view),insets=object(label.insets);
    const content=stringValue(label.text),style=object(label.paragraphFormat);
    const size=numeric(label.fontSize)||11,leading=docxParagraphLeading(style,size);
    const lines=docxLineRules(style,{},content);
    const caption=element('span','word-native-shape-label',content);
    const edge=(extent:number,offset:number,side:string,gap=0)=>
      'calc('+offset/extent*100+'% + '+(numeric(insets[side])+gap)+'pt)';
    const width=numeric(view.width),height=numeric(view.height);
    Object.assign(caption.style,{
      left:edge(width,numeric(bounds.left),'left'),right:edge(width,width-numeric(bounds.right),'right'),
      top:edge(height,numeric(bounds.top),'top',docxParagraphGap(style,'spaceBefore',leading)),
      bottom:edge(height,height-numeric(bounds.bottom),'bottom',docxParagraphGap(style,'spaceAfter',leading)),
      whiteSpace:label.wrap===false?'pre':'pre-wrap',lineBreak:lines.lineBreak,wordBreak:lines.wordBreak,
      overflowWrap:lines.overflowWrap||'anywhere',lineHeight:leading+'pt',
      color:stringValue(label.color),fontSize:size+'pt',
      fontFamily:stringValue(lines.eastAsian && label.eastAsiaFont || label.fontFamily),
      fontWeight:label.bold?'bold':'normal',fontStyle:label.italic?'italic':'normal',
      transform:'scale('+(drawing.flipH?-1:1)+','+(drawing.flipV?-1:1)+')',
    });
    if(frame.hasAttribute('aria-label'))frame.setAttribute('aria-label',frame.getAttribute('aria-label')+' '+caption.textContent);
    frame.append(caption);
  }
}

export function renderWordShape(drawing: Fields, fallback: string, selectable: boolean, edit?: {
  signal: AbortSignal; label: (index: number) => string; commit: (handle: number, values: Record<string, number>) => void;
  pathLabel: (title: Caption) => string; editPath: (point: WordPathPoint) => void;
  transform?: WordDrawingControls;
}): HTMLElement {
  const model = object(drawing.geometryDetail);
  const frame = element('span','word-native-vector');
  frame.dataset.wordNativeShape = stringValue(drawing.drawingId ?? drawing.id);
  frame.dataset.wordShapeGeometry = stringValue(model.preset || model.kind);
  const width = numeric(drawing.width) || 180, height = numeric(drawing.height) || 100;
  frame.style.width = width + 'pt';
  frame.style.height = height + 'pt';
  frame.setAttribute('role','img');
  frame.setAttribute('aria-label',stringValue(drawing.alt || drawing.name) || fallback);
  const angle = numeric(drawing.rotation);
  if (angle || drawing.flipH || drawing.flipV) {
    frame.style.transform = 'rotate(' + angle + 'deg) scale(' + (drawing.flipH ? -1 : 1) + ',' + (drawing.flipV ? -1 : 1) + ')';
  }
  if (selectable) {
    frame.tabIndex = 0;
    frame.contentEditable = 'false';
  }
  const graph = wordShapeOutline(drawing);
  if (graph) {
    frame.style.pointerEvents = 'none';
    frame.append(graph);
    appendWordShapeCaption(frame,drawing);
    rememberWordShape(frame, graph, drawing);
    if (edit?.transform) mountWordDrawingControls(frame, frame, drawing, width, height, edit.transform);
    if (edit && drawing.noAdjustHandles !== true) void mountWordShapeAdjustments(frame, graph, model, edit);
    if (edit) void mountWordPathPoints(frame, graph, drawing, edit.signal, edit.pathLabel, edit.editPath);
  }
  else frame.append(element('span','word-diagram-fallback',fallback));
  return frame;
}

async function mountWordShapeAdjustments(frame: HTMLElement, vector: SVGSVGElement, model: Fields, edit: {
  signal: AbortSignal; label: (index: number) => string; commit: (handle: number, values: Record<string, number>) => void;
}): Promise<void> {
  const geometry = model;
  const points = records(model.handles);
  const view = object(model.view);
  const width = numeric(view.width), height = numeric(view.height);
  if (!points.length || !isWordGeometry(geometry) || !(width > 0 && height > 0)) return;
  const { drawingShapeHandleAxes, resolveDrawingShapeGeometry, solveDrawingShapeHandle } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (edit.signal.aborted) return;
  const controls = element('span', 'word-shape-adjustments');
  const outlines = [...vector.querySelectorAll<SVGPathElement>(':scope > path')];
  const original = outlines.map(path => path.getAttribute('d') ?? '');
  const badge = element('span', 'word-shape-adjustment-value');
  badge.hidden = true;
  badge.setAttribute('aria-hidden', 'true');
  controls.append(badge);
  const handles = points.map((point, index) => {
    const axes = drawingShapeHandleAxes(geometry, width, height, index);
    if (!axes.length) return undefined;
    const grip = element('button', 'word-shape-adjustment');
    grip.type = 'button';
    grip.dataset.wordShapeAdjustment = String(index);
    grip.dataset.wordShapeAdjustmentKind = String(point.kind);
    grip.title = edit.label(index + 1);
    grip.setAttribute('aria-label', grip.title);
    grip.contentEditable = 'false';
    controls.append(grip);
    return grip;
  });
  const place = (positions: Fields[]) => {
    for (const [index, point] of positions.entries()) {
      const grip = handles[index];
      if (!grip) continue;
      grip.style.left = numeric(point.x) / width * 100 + '%';
      grip.style.top = numeric(point.y) / height * 100 + '%';
    }
  };
  place(points);
  // Adjustment diamonds stay on the native path. If one covers a resize
  // grip, move only that grip just beyond the frame. Resizing uses deltas.
  for(const grip of frame.querySelectorAll<HTMLElement>('[data-word-resize]')){
    if (!grip.dataset.wordResize) continue;
    const [x=0,y=0]=grip.dataset.wordResize.split(',').map(Number);
    const left=width*(x+1)/2,top=height*(y+1)/2;
    if(!points.some((p,i)=>handles[i]&&Math.hypot(numeric(p.x)-left,numeric(p.y)-top)<12*9525))continue;
    const offset=(n:number)=>'calc('+n*17+'px / var(--word-page-zoom, 1))';
    const nearRotation=x===0&&y===-1;
    grip.style.marginLeft=offset(nearRotation?1:x);
    grip.style.marginTop=offset(nearRotation?0:y);
  }
  for (const [index, grip] of handles.entries()) {
    if (!grip) continue;
    const point = itemAt(points, index);
    const axes = drawingShapeHandleAxes(geometry, width, height, index);
    const solve = (at: { x: number; y: number }) => solveDrawingShapeHandle(geometry, width, height, index, at);
    const commit = (values: Record<string, number>) => { if (Object.keys(values).length) edit.commit(index, values) };
    grip.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      const inverse = vector.getScreenCTM()?.inverse();
      if (!inverse) return;
      start.preventDefault();
      start.stopPropagation();
      grip.focus({ preventScroll: true });
      const gesture = new AbortController();
      const signal = gesture.signal;
      edit.signal.addEventListener('abort', () => gesture.abort(), { once: true, signal });
      grip.addEventListener('lostpointercapture', () => gesture.abort(), { once: true, signal });
      const local = (event: PointerEvent) => new DOMPoint(event.clientX, event.clientY).matrixTransform(inverse);
      let moving = false;
      let queued = 0;
      trackPointer(start, signal, event => {
        if (!moving) {
          if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
          moving = true;
          grip.setPointerCapture(start.pointerId);
        }
        event.preventDefault();
        event.stopPropagation();
        cancelAnimationFrame(queued);
        queued = requestAnimationFrame(() => {
          const values = solve(local(event));
          const updated = resolveDrawingShapeGeometry({ ...geometry, adjustments: [...geometry.adjustments,
            ...Object.entries(values).map(([name, value]) => ({ name, formula: 'val ' + value }))] }, width, height);
          if (!('paths' in updated)) return;
          outlines.forEach((path, at) => { const next = updated.paths[at]; if (next) path.setAttribute('d', next.d) });
          place(updated.handles);
          badge.hidden = false;
          badge.textContent = axes.map(axis => {
            const value = values[axis.name] ?? axis.current;
            return axis.axis === 'angle' ? (value / 60000).toFixed(1) + '°' : String(value);
          }).join(' / ');
        });
      }, end => {
        gesture.abort();
        if (grip.hasPointerCapture(start.pointerId)) grip.releasePointerCapture(start.pointerId);
        cancelAnimationFrame(queued);
        badge.hidden = true;
        outlines.forEach((path, at) => path.setAttribute('d', itemAt(original, at)));
        place(points);
        if (end && moving) {
          end.preventDefault();
          end.stopPropagation();
          commit(solve(local(end)));
        }
      });
    }, { signal: edit.signal });
    grip.addEventListener('keydown', event => {
      if (event.isComposing) return;
      const steps: Record<string, [number, number]> = { ArrowLeft: [-1,0], ArrowRight: [1,0], ArrowUp: [0,-1], ArrowDown: [0,1] };
      const step = steps[event.key];
      if (!step) return;
      event.preventDefault();
      event.stopPropagation();
      const factor = event.shiftKey ? .1 : .01;
      commit(solve({ x: numeric(point.x) + step[0] * width * factor, y: numeric(point.y) + step[1] * height * factor }));
    }, { signal: edit.signal });
  }
  if (handles.some(Boolean)) frame.append(controls);
}
