import type { Caption } from './office-ribbon.js';
import { pdfTextMarkupQuad } from './pdf-text-markup.js';

type InlineTextRun = Record<string, unknown> & { text: string; editTarget: Record<string, unknown> };
type PdfTextRunChange = {
  operation: 'replaceText' | 'setTextBlockGeometry';
  pageNumber: number;
  target: Record<string, unknown>;
  text: string;
  runTexts?: string[];
};
export type PdfInlineTextChange = PdfTextRunChange | {
  operation: 'batch';
  pageNumber: number;
  edits: PdfTextRunChange[];
} | {
  operation: 'appendText';
  pageNumber: number;
  documentId: string;
  revision: number;
  x: number;
  y: number;
  fontSize: number;
  boxWidth?: number;
  boxHeight?: number;
  text: string;
};

type SurfacePoint = { x: number; y: number };
type Fields = Record<string, unknown>;
type SelectionLayout = { width:number; height:number; runs:readonly {item:Fields; start:number}[] };
type CaretLine = { baseline:number; stops:{offset:number;x:number}[] };
type TextBlock = {
  text: string;
  start: SurfacePoint;
  end: SurfacePoint;
  bottom: SurfacePoint;
  lineHeight?: number;
  target: Record<string, unknown>;
  runs?: InlineTextRun[];
  constrainedWidth?: boolean;
};
type TextAddition = {
  x: number;
  y: number;
  fontSize: number;
  boxWidth?: number;
  boxHeight?: number;
  documentId: string;
  revision: number;
  topLeft: SurfacePoint;
  topRight: SurfacePoint;
  bottomLeft: SurfacePoint;
};

type Entry = {
  anchor: HTMLElement;
  surface: HTMLElement;
  pageNumber: number;
  start: number;
  end: number;
  pageWidth?:number;
  sourcePage?: Fields;
  layout?: (page:Fields,text:string) => SelectionLayout | undefined;
  block?: TextBlock;
} & ({ run: InlineTextRun; addition?: undefined } | { run?: undefined; addition: TextAddition });

type ActiveEdit = Entry & {
  frame: HTMLElement;
  input: HTMLInputElement | HTMLTextAreaElement;
  original: string;
  error: HTMLElement;
  events: AbortController;
  preview?: HTMLCanvasElement;
  selectionPaint?: SVGSVGElement;
  projectedPage?: Fields;
  projectedText?: string;
  verticalCaret?: { offset:number; line:number; x:number };
  previewRequest?: AbortController;
  previewFrame?: number;
  runs?: { source: InlineTextRun; text: string }[];
  beforeInput?: { start: number; end: number };
  composing: boolean;
  afterComposition?: PromiseWithResolvers<void>;
  pending?: Promise<void>;
};

const nativeEditNotices = new Map<unknown, Caption>([
  ['shaped-cluster', ['请选择整段文字，使用「用替换字体编辑」重新排版。','Select the whole run and use Edit with a replacement font to reshape it.']],
  ['text-clip', ['此文字定义页面剪裁范围，需保留原字形。', 'This text defines a clipping region and requires its original glyphs.']],
  ['invisible', ['此段为不可见文字。', 'This is an invisible text run.']],
  ['vertical', ['此竖排编码或推进方向无法可靠回写。请保留原列。', 'This vertical encoding or advance cannot be written back reliably.']],
  ['type3', ['此段使用 Type 3 字形，可通过「编辑选中文字」保留原字体进行修改。', 'This run uses Type 3 glyphs. Edit selected text to keep the original font.']],
  ['conflicting-map', ['同一字符代码存在不同的 Unicode 映射，无法可靠修改。','Conflicting Unicode mappings prevent reliable editing.']],
  ['unmapped', ['部分字形缺少可靠的 Unicode 映射。', 'Some glyphs lack a reliable Unicode mapping.']],
  ['ligature', ['此段含多个字符共用的连字字形。', 'Some characters share a single ligature glyph.']],
  ['form-content', ['文字位于 Form XObject 中，可按当前实例选择或查找。', 'Text inside a Form XObject can be selected or found in this instance.']],
  ['shared-stream', ['多个页面位置共用此文字流，可选择或查找文字。', 'Several page locations share this stream. The text supports selection and search.']],
]);

export function pdfNativeEditNotice(run?: Record<string, unknown>): Caption | undefined {
  if (!run || run.source === 'ocr' || run.ocrBlock) return;
  return nativeEditNotices.get(run.nativeEditRestriction)
    ?? (run.glyphOutlineStatus === 'missing'
      ? ['此段的原字形轮廓无法可靠重建。', 'The original outlines for this text cannot be reproduced reliably.'] : undefined);
}

export function editablePdfInlineRun(run: Record<string, unknown> | undefined): InlineTextRun | undefined {
  if (!run || typeof run.text !== 'string' || !run.text.length || /[\r\n]/u.test(run.text) || run.source === 'ocr'
    || run.ocrBlock || run.glyphOutlineStatus === 'not-painted' || pdfNativeEditNotice(run)) return;
  const target = run.editTarget as InlineTextRun['editTarget'] | undefined;
  if (!target || typeof target.documentId !== 'string' || !Number.isSafeInteger(target.revision) || typeof target.nodeId !== 'string') return;
  return run as InlineTextRun;
}

export function createPdfInlineTextEditor(options: {
  signal: AbortSignal;
  label: string;
  displayUnit: ()=>'pt'|'mm';
  viewport: HTMLElement;
  edit: (change: PdfInlineTextChange) => Promise<void>;
  project: (change: PdfInlineTextChange, signal: AbortSignal) => Promise<{ canvas:HTMLCanvasElement; page:Fields }>;
}) {
  const { signal, label, viewport, edit: apply, project } = options;
  let active: ActiveEdit | undefined;
  let opening = 0;

  function stopPreview(edit: ActiveEdit): void {
    edit.previewRequest?.abort();
    if (edit.previewFrame !== undefined) cancelAnimationFrame(edit.previewFrame);
    edit.previewFrame = undefined;
  }

  function close(edit: ActiveEdit): void {
    if (active === edit) active = undefined;
    stopPreview(edit);
    edit.preview?.remove();
    edit.selectionPaint?.remove();
    edit.events.abort();
    edit.afterComposition?.resolve();
    edit.frame.remove();
  }

  function cancel(): void {
    opening++;
    if (!active) return;
    const edit = active;
    const restore = document.activeElement === edit.input;
    close(edit);
    if (restore && !signal.aborted && edit.anchor.isConnected) edit.anchor.focus({ preventScroll: true });
  }

  function syncRuns(edit: ActiveEdit): void {
    const runs = edit.runs;
    if (!runs) return;
    const before = runs.map(run => run.text).join('');
    const after = edit.input.value;
    const selection = edit.beforeInput;
    edit.beforeInput = undefined;
    if (before === after) return;
    let start = 0;
    let end = before.length;
    let nextEnd = after.length;
    if (selection && after.length >= selection.start + before.length - selection.end
      && after.startsWith(before.slice(0, selection.start)) && after.endsWith(before.slice(selection.end))) {
      start = selection.start;
      end = selection.end;
      nextEnd = after.length - (before.length - end);
    } else {
      while (start < before.length && start < after.length && before[start] === after[start]) start++;
      while (end > start && nextEnd > start && before[end - 1] === after[nextEnd - 1]) {
        end--;
        nextEnd--;
      }
    }
    let offset = 0;
    const positions = runs.map(run => {
      const first = offset;
      offset += run.text.length;
      return { run, first, last: offset };
    });
    const inserted = after.slice(start, nextEnd);
    const owner = positions.find(pos => pos.first <= start && start < pos.last)
      ?? positions.findLast(pos => pos.first < start && start <= pos.last) ?? positions[0];
    for (const pos of positions) {
      if (pos !== owner && (pos.last <= start || end <= pos.first)) continue;
      const left = Math.max(0, Math.min(pos.run.text.length, start - pos.first));
      const right = Math.max(left, Math.min(pos.run.text.length, end - pos.first));
      pos.run.text = pos.run.text.slice(0, left) + (pos === owner ? inserted : '') + pos.run.text.slice(right);
    }
  }

  function change(edit: ActiveEdit): PdfInlineTextChange {
    const text = edit.input.value;
    if (edit.addition) {
      const { x, y, fontSize, boxWidth, boxHeight, documentId, revision } = edit.addition;
      return { operation: 'appendText', pageNumber: edit.pageNumber, x, y, fontSize, boxWidth, boxHeight, documentId, revision, text };
    }
    if (edit.runs) {
      syncRuns(edit);
      if (edit.block && (edit.block.constrainedWidth || text.includes('\n') || edit.original.includes('\n'))) {
        return {operation:'setTextBlockGeometry',pageNumber:edit.pageNumber,target:edit.block.target,text,
          runTexts:edit.runs.map(run=>run.text)};
      }
      const edits: PdfTextRunChange[] = edit.runs.filter(run => run.text !== run.source.text).map(run => ({
        operation: 'replaceText', pageNumber: edit.pageNumber, target: run.source.editTarget, text: run.text,
      }));
      return { operation: 'batch', pageNumber: edit.pageNumber, edits };
    }
    const block = edit.block;
    const useBlock = block && (block.text !== edit.run.text || text.includes('\n') || block.constrainedWidth);
    return {
      operation: useBlock ? 'setTextBlockGeometry' : 'replaceText',
      pageNumber: edit.pageNumber, target: useBlock ? block.target : edit.run.editTarget, text,
    };
  }

  function fallback(edit: ActiveEdit, message: string): void {
    edit.preview?.remove();
    edit.preview = undefined;
    edit.frame.dataset.pdfUnprojected = '';
    edit.error.textContent = message;
    edit.error.hidden = false;
  }

  const isChanged = (edit: ActiveEdit) => edit.runs
    ? edit.runs.some(run => run.text !== run.source.text) : edit.input.value !== edit.original;

  function currentLayout(edit:ActiveEdit): SelectionLayout | undefined {
    const text=edit.input.value;
    const page = text===edit.original ? edit.sourcePage : text===edit.projectedText ? edit.projectedPage : undefined;
    if (page && !edit.composing) return edit.layout?.(page,text);
  }

  const graphemes=new Intl.Segmenter(undefined,{granularity:'grapheme'});
  const rightToLeft=/[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/u;
  function caretLines(layout:SelectionLayout,text:string): CaretLine[] {
    const matrix=layout.runs[0]?.item.transform;
    if (!Array.isArray(matrix) || !Number.isFinite(matrix[0]) || !Number.isFinite(matrix[1])) return [];
    const magnitude=Math.hypot(matrix[0],matrix[1]);
    if (!magnitude) return [];
    const along=matrix[0]/magnitude, up=matrix[1]/magnitude;
    const boundaries=new Set([text.length,...[...graphemes.segment(text)].map(part=>part.index)]);
    const lines:CaretLine[]=[];
    for (const {item,start} of layout.runs) {
      if (typeof item.text!=='string' || !Array.isArray(item.advances) || !item.advances.length) continue;
      const x=Number(item.x),y=Number(item.y),width=Number(item.width);
      if (![x,y,width].every(Number.isFinite)) continue;
      const baseline=y*along-x*up, origin=x*along+y*up;
      const last=lines.at(-1);
      const line=last && Math.abs(last.baseline-baseline)<.1 ? last : {baseline,stops:[]};
      if (line!==last) lines.push(line);
      const total=item.advances.reduce((sum,[,advance])=>sum+Number(advance),0);
      if (!(total>0)) continue;
      let offset=start, advance=0;
      if (boundaries.has(offset)) line.stops.push({offset,x:origin});
      for (const [character,pitch] of item.advances) {
        offset+=String(character).length;
        advance+=Number(pitch);
        if (boundaries.has(offset)) line.stops.push({offset,x:origin+advance*width/total});
      }
    }
    return lines.filter(line=>line.stops.length>0);
  }

  function moveCaret(edit:ActiveEdit,event:KeyboardEvent): boolean {
    if(edit.run?.writingMode===1)return false;
    if (!(edit.input instanceof HTMLTextAreaElement) || event.ctrlKey || event.metaKey || event.altKey
      || !['ArrowUp','ArrowDown','Home','End'].includes(event.key)) return false;
    const layout=currentLayout(edit);
    const lines=layout ? caretLines(layout,edit.input.value) : [];
    if (lines.length<2) return false;
    const {selectionStart:start,selectionEnd:end,selectionDirection:direction}=edit.input;
    const offset=direction==='backward' ? start : end;
    const saved=edit.verticalCaret?.offset===offset ? edit.verticalCaret : undefined;
    const line=saved?.line ?? lines.findIndex(({stops})=>offset>=stops[0]!.offset && offset<=stops.at(-1)!.offset);
    if (line<0) return false;
    const stops=lines[line]!.stops;
    const position=stops.find(stop=>stop.offset>=offset) ?? stops.at(-1)!;
    let destination=position;
    const vertical=event.key==='ArrowUp' || event.key==='ArrowDown';
    if (vertical) {
      const next=Math.max(0,Math.min(lines.length-1,line+(event.key==='ArrowDown' ? 1 : -1)));
      const goal=saved?.x ?? position.x;
      const candidates=lines[next]!.stops;
      destination=next===line ? position
        : candidates.reduce((near,stop)=>Math.abs(stop.x-goal)<Math.abs(near.x-goal) ? stop : near);
      edit.verticalCaret={offset:destination.offset,line:next,x:goal};
    } else {
      destination=(event.key==='Home' ? stops[0] : stops.at(-1))!;
      edit.verticalCaret=undefined;
    }
    const anchor=event.shiftKey ? direction==='backward' ? end : start : destination.offset;
    edit.input.setSelectionRange(Math.min(anchor,destination.offset),Math.max(anchor,destination.offset),
      anchor>destination.offset ? 'backward' : 'forward');
    paintSelection(edit);
    return true;
  }

  function paintSelection(edit: ActiveEdit): void {
    const input = edit.input;
    const start = input.selectionStart, end = input.selectionEnd;
    const projectCaret=start===end && (edit.run?.writingMode===1 || rightToLeft.test(input.value) || !!edit.runs || !!edit.addition || input.value.includes('\n'));
    const layout = start!==null && end!==null && (start<end || projectCaret) ? currentLayout(edit) : undefined;
    edit.selectionPaint?.remove();
    edit.selectionPaint=undefined;
    delete edit.frame.dataset.pdfProjectedSelection;
    delete edit.frame.dataset.pdfProjectedCaret;
    if (!layout || start===null || end===null) return;
    const namespace='http://www.w3.org/2000/svg';
    const layer=document.createElementNS(namespace,'svg');
    layer.classList.add('pdf-inline-selection');
    layer.setAttribute('viewBox','0 0 '+layout.width+' '+layout.height);
    layer.setAttribute('preserveAspectRatio','none');
    layer.setAttribute('aria-hidden','true');
    for (const {item,start:offset} of layout.runs) {
      if(item.writingMode===1 && Array.isArray(item.verticalGlyphs)) {
        for(const {start:first,end:last,points} of item.verticalGlyphs) {
          if(!Array.isArray(points)||points.length!==8||!points.every(Number.isFinite))continue;
          if(projectCaret) {
            const edge=start===offset+first ? 0 : start===offset+last && last===String(item.text).length ? 4 : -1;
            if(edge<0)continue;
            const line=document.createElementNS(namespace,'line');
            line.classList.add('pdf-inline-caret');
            line.setAttribute('vector-effect','non-scaling-stroke');
            line.setAttribute('x1',String(points[edge]));
            line.setAttribute('y1',String(layout.height-points[edge+1]));
            line.setAttribute('x2',String(points[edge+2]));
            line.setAttribute('y2',String(layout.height-points[edge+3]));
            layer.append(line);
          } else if(start<offset+last && end>offset+first) {
            const shape=document.createElementNS(namespace,'polygon');
            shape.setAttribute('points',[0,2,4,6].map(i=>points[i]+','+(layout.height-points[i+1])).join(' '));
            layer.append(shape);
          }
        }
        continue;
      }
      if (projectCaret && typeof item.text==='string' && start>=offset && start<=offset+item.text.length) {
        const quad=pdfTextMarkupQuad(item,0,item.text.length);
        const advances=Array.isArray(item.advances) ? item.advances : [];
        if (!quad || !advances.length) continue;
        let length=offset, pitch=0, total=0;
        for (const [character,width] of advances) {
          length+=String(character).length;
          if (length<=start) pitch+=Number(width);
          total+=Number(width);
        }
        if (!(total>0)) continue;
        const ratio=pitch/total;
        const line=document.createElementNS(namespace,'line');
        line.classList.add('pdf-inline-caret');
        line.setAttribute('vector-effect','non-scaling-stroke');
        for (const [label,index] of [[1,0],[2,2]] as const) {
          const from=quad[index]!, to=quad[index+1]!;
          line.setAttribute('x'+label,String(from.x+(to.x-from.x)*ratio));
          line.setAttribute('y'+label,String(layout.height-from.y-(to.y-from.y)*ratio));
        }
        layer.append(line);
        break;
      }
      if (typeof item.text!=='string' || offset>=end || offset+item.text.length<=start) continue;
      const quad=pdfTextMarkupQuad(item,Math.max(0,start-offset),Math.min(item.text.length,end-offset));
      if (!quad) continue;
      const shape=document.createElementNS(namespace,'polygon');
      shape.setAttribute('points',[0,1,3,2].map(index=>quad[index]!.x+','+(layout.height-quad[index]!.y)).join(' '));
      layer.append(shape);
    }
    if (!layer.childElementCount) return;
    edit.selectionPaint=layer;
    edit.surface.append(layer);
    edit.frame.setAttribute(projectCaret ? 'data-pdf-projected-caret' : 'data-pdf-projected-selection','');
  }

  function updatePreview(edit: ActiveEdit): void {
    stopPreview(edit);
    paintSelection(edit);
    if (!isChanged(edit)) {
      if(edit.run?.writingMode===1)edit.frame.style.height=edit.anchor.style.height;
      edit.preview?.remove();
      edit.preview = undefined;
      delete edit.frame.dataset.pdfUnprojected;
      return;
    }
    edit.previewFrame = requestAnimationFrame(async () => {
      edit.previewFrame = undefined;
      const request = edit.previewRequest = new AbortController();
      const cancel = AbortSignal.any([signal, edit.events.signal, request.signal]);
      try {
        const text = edit.input.value;
        const {canvas,page} = await project(change(edit), cancel);
        if (cancel.aborted || active !== edit || !edit.frame.isConnected) return;
        canvas.className = 'pdf-inline-page-preview';
        canvas.setAttribute('aria-hidden', 'true');
        if (edit.preview) edit.preview.replaceWith(canvas);
        else edit.surface.prepend(canvas);
        edit.preview = canvas;
        edit.projectedPage=page;
        edit.projectedText=text;
        if(edit.run?.writingMode===1) {
          const layout=currentLayout(edit);
          const item=layout?.runs[0]?.item;
          if(layout && Array.isArray(item?.verticalGlyphs)){
            let top=-Infinity,bottom=Infinity;
            for(const {points} of item.verticalGlyphs)for(let i=1;i<points.length;i+=2){
              top=Math.max(top,points[i]);
              bottom=Math.min(bottom,points[i]);
            }
            if (top>bottom)edit.frame.style.height=(top-bottom)/layout.height*100+'%';
          }
        }
        delete edit.frame.dataset.pdfUnprojected;
        paintSelection(edit);
      } catch (error) {
        if (!cancel.aborted && active === edit) fallback(edit, error instanceof Error ? error.message : String(error));
      }
    });
  }

  function commit(): Promise<void> {
    const edit = active;
    if (!edit) return Promise.resolve();
    if (edit.composing) {
      const untilConfirmed = edit.afterComposition ??= Promise.withResolvers<void>();
      return untilConfirmed.promise.then(() => active === edit ? commit() : undefined);
    }
    if (edit.pending) return edit.pending;
    syncRuns(edit);
    const restore = document.activeElement === edit.input;
    if (!isChanged(edit)) {
      close(edit);
      if (restore && edit.anchor.isConnected) edit.anchor.focus({ preventScroll: true });
      return Promise.resolve();
    }
    edit.frame.setAttribute('aria-busy', 'true');
    edit.input.readOnly = true;
    edit.error.hidden = true;
    const draft = change(edit);
    stopPreview(edit);
    edit.pending = Promise.resolve().then(async () => {
      if (signal.aborted || active !== edit) return;
      if (restore && document.activeElement === edit.input) viewport.focus({ preventScroll: true });
      await apply(draft);
    }).then(() => close(edit), error => {
      if (active === edit) {
        edit.pending = undefined;
        edit.input.readOnly = false;
        edit.frame.removeAttribute('aria-busy');
        fallback(edit, error instanceof Error ? error.message : String(error));
        edit.input.setAttribute('aria-invalid', 'true');
        if (edit.frame.isConnected) edit.input.focus({ preventScroll: true });
      }
      throw error;
    });
    return edit.pending;
  }

  const receive = () => { void commit().catch(() => {}); };

  async function open(entry: Entry): Promise<void> {
    if (signal.aborted || !entry.anchor.isConnected) return;
    if (active?.anchor === entry.anchor) {
      active.input.focus({ preventScroll: true });
      return;
    }
    const requested = ++opening;
    if (active) {
      try { await commit(); }
      catch { return; }
    }
    if (signal.aborted || requested !== opening || !entry.anchor.isConnected) return;
    const frame = document.createElement('div');
    frame.className = 'pdf-inline-text';
    frame.style.left = entry.anchor.style.left;
    frame.style.top = entry.anchor.style.top;
    frame.style.fontSize = entry.anchor.style.fontSize;
    frame.style.transform = entry.anchor.style.transform;
    frame.style.inlineSize = Math.max(1, entry.anchor.offsetWidth) / Math.max(1, entry.surface.clientWidth) * 100 + '%';
    const appearance = entry.run?.editorAppearance as Record<string,unknown> | undefined;
    if (appearance) {
      const family = typeof appearance.fontName==='string' ? appearance.fontName.replace(/^[A-Z]{6}\+/u,'') : '';
      if (family.startsWith('Times')) frame.style.fontFamily = '"Times New Roman",Times,serif';
      else if (family.startsWith('Courier')) frame.style.fontFamily = '"Courier New",Courier,monospace';
      else if (family.startsWith('Helvetica')) frame.style.fontFamily = 'Helvetica,Arial,sans-serif';
      else if (family) frame.style.fontFamily = JSON.stringify(family) + ',sans-serif';
      frame.style.fontWeight = appearance.bold===true ? '700' : '400';
      frame.style.fontStyle = appearance.italic===true ? 'italic' : 'normal';
      const color = appearance.color;
      if (Array.isArray(color) && color.length===3 && color.every(Number.isFinite)) {
        frame.style.setProperty('--pdf-inline-ink', 'rgb(' + color.map(channel=>Math.round(channel*255)).join(',') + ')');
      }
      if (typeof appearance.spacing === 'number' && Number.isFinite(appearance.spacing)) {
        const size = typeof entry.run?.fontSize === 'number' ? entry.run.fontSize : 0;
        if (size > 0) frame.style.letterSpacing = appearance.spacing / size + 'em';
      }
    }
    const input = entry.block || entry.addition ? document.createElement('textarea') : document.createElement('input');
    const rectangle = entry.addition ? {
      start: entry.addition.topLeft, end: entry.addition.topRight, bottom: entry.addition.bottomLeft,
    } : entry.block;
    let dimensions:HTMLElement|undefined;
    if (rectangle) {
      const { start, end, bottom } = rectangle;
      const width = entry.surface.clientWidth;
      const height = entry.surface.clientHeight;
      const inlineX = (end.x - start.x) * width;
      const inlineY = (end.y - start.y) * height;
      const blockSize = Math.hypot((bottom.x - start.x) * width, (bottom.y - start.y) * height);
      if (entry.pageWidth && (entry.addition || entry.block?.constrainedWidth)) {
        const unit=options.displayUnit();
        const factor=entry.pageWidth/Math.max(1,width)*(unit==='mm'?25.4/72:1);
        const measure=(length:number)=>Number((length*factor).toFixed(1));
        dimensions=document.createElement('span');
        dimensions.className='pdf-inline-text-dimensions';
        dimensions.textContent=`${measure(Math.hypot(inlineX,inlineY))} × ${measure(blockSize)} ${unit}`;
      }
      frame.dataset.textBlock = '';
      frame.style.left = start.x * 100 + '%';
      frame.style.top = start.y * 100 + '%';
      frame.style.transformOrigin = '0 0';
      frame.style.transform = 'rotate(' + Math.atan2(inlineY, inlineX) + 'rad)';
      frame.style.inlineSize = Math.hypot(inlineX, inlineY) / Math.max(1, width) * 100 + '%';
      frame.style.setProperty('--pdf-inline-text-height', blockSize / Math.max(1, width) * 100 + 'cqw');
      if (entry.addition) {
        frame.dataset.pdfTextAddition = '';
        frame.style.fontSize = (entry.addition.fontSize / (entry.pageWidth || width)) * 100 + 'cqw';
        frame.style.lineHeight = '1.2';
      }
    }
    if (input instanceof HTMLInputElement) input.type = 'text';
    if (input instanceof HTMLTextAreaElement && entry.block?.lineHeight
      && (entry.block.constrainedWidth || entry.block.text.includes('\n'))) {
      frame.style.lineHeight=entry.block.lineHeight+'cqw';
    }
    if (entry.block && entry.block.text === entry.run?.text && !entry.block.constrainedWidth) {
      frame.dataset.pdfSingleNativeRun = '';
    }
    if(entry.run?.writingMode===1) {
      frame.dataset.pdfVerticalEditor='';
      frame.style.width=entry.anchor.style.width;
      frame.style.height=entry.anchor.style.height;
      frame.style.minInlineSize='0';
    }
    input.className = 'pdf-inline-text-input';
    input.setAttribute('aria-label', label);
    input.setAttribute('autocomplete', 'off');
    input.spellcheck = false;
    const original = entry.block?.text ?? entry.run?.text ?? '';
    input.value = original;
    const error = document.createElement('div');
    error.className = 'pdf-inline-text-error';
    error.setAttribute('role', 'alert');
    error.hidden = true;
    const events = new AbortController();
    const listener = { signal: events.signal };
    const edit: ActiveEdit = { ...entry, frame, input, error, events, original, composing: false,
      runs: entry.block?.runs?.map(source => ({ source, text: source.text })) };
    active = edit;
    frame.append(input, error);
    if (dimensions) frame.append(dimensions);
    for (const name of ['pointerdown', 'pointermove', 'pointerup', 'click', 'dblclick', 'contextmenu', 'cut', 'copy', 'paste']) {
      frame.addEventListener(name, event => event.stopPropagation(), listener);
    }
    input.addEventListener('compositionstart', () => { edit.composing = true; paintSelection(edit) }, listener);
    input.addEventListener('compositionend', () => {
      edit.composing = false;
      const waiting = edit.afterComposition;
      edit.afterComposition = undefined;
      waiting?.resolve();
      updatePreview(edit);
    }, listener);
    input.addEventListener('input', () => {
      edit.verticalCaret=undefined;
      syncRuns(edit);
      edit.error.hidden = true;
      input.removeAttribute('aria-invalid');
      updatePreview(edit);
    }, listener);
    input.addEventListener('selectionchange',()=>paintSelection(edit),listener);
    input.addEventListener('focus',()=>paintSelection(edit),listener);
    input.addEventListener('blur',()=>paintSelection(edit),listener);
    input.addEventListener('pointerdown',()=>{ edit.verticalCaret=undefined },listener);
    if (edit.runs) {
      input.addEventListener('beforeinput', () => {
        if (input.selectionStart !== null && input.selectionEnd !== null) {
          edit.beforeInput = { start: input.selectionStart, end: input.selectionEnd };
        }
      }, listener);
    }
    const keyboardTarget: HTMLElement = input;
    keyboardTarget.addEventListener('keydown', event => {
      if (event.isComposing || edit.composing || event.keyCode === 229) {
        event.stopPropagation();
        return;
      }
      if (moveCaret(edit,event)) {
        event.preventDefault();
        event.stopPropagation();
        return;
      }
      if (event.key==='ArrowLeft' || event.key==='ArrowRight') edit.verticalCaret=undefined;
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (!edit.pending) cancel();
      } else if (event.key === 'Enter' && (!edit.block && !edit.addition || event.ctrlKey || event.metaKey ||
        (!event.shiftKey && !edit.original.includes('\n') && !input.value.includes('\n')))) {
        event.preventDefault();
        event.stopPropagation();
        receive();
      }
    }, listener);
    keyboardTarget.addEventListener('blur', event => {
      if (event.relatedTarget instanceof Node && viewport.contains(event.relatedTarget)) receive();
    }, listener);
    entry.surface.append(frame);
    input.focus({ preventScroll: true });
    input.setSelectionRange(entry.start, entry.end);
    paintSelection(edit);
  }

  viewport.addEventListener('pointerdown', event => {
    if (active && event.target instanceof Node && !active.frame.contains(event.target)) receive();
  }, { capture: true, signal });
  signal.addEventListener('abort', cancel, { once: true });
  return { open, commit, cancel, hasEdit: () => active !== undefined, owns: (surface: HTMLElement) => active?.surface === surface };
}
