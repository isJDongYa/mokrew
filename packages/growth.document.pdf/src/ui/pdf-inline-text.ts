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
import { setOptionalField, optionalField, itemAt, numbers, finite, isList, isObject } from '@mokrew/contracts/field-values';
import { isMatrix, isGlyphRun, isQuad } from '@mokrew/contracts/pdf-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { pdfRunCaption, placePdfTextTools, type PdfContext } from './pdf-context.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { pdfTextMarkupQuad } from './pdf-text-markup.js';
import { flag, list, optional, shape, text } from '@mokrew/contracts/response-checks';
import type { PdfAstSelection, PdfTextItemSnapshot, PdfTextAnchor } from '../engine/pdfRuntime/pdfTypes.js';
import type { PdfOperation } from './pdf-edit.js';
import type { PdfSelection } from './pdf-selection.js';

// A draft addresses the selected revision. Retain the original target object,
// including the stream and Form XObject information checked on dispatch.
type InlineTarget = Required<Pick<PdfAstSelection,'nodeId'|'documentId'|'revision'>>
  & Pick<PdfTextAnchor,'streamObjectNumber'|'streamGenerationNumber'|'operatorIndex'|'textOperandIndex'>;
const isInlinePosition=shape<InlineTarget>({
  nodeId:text,documentId:text,revision:finite,
  streamObjectNumber:finite,streamGenerationNumber:finite,operatorIndex:finite,textOperandIndex:finite,
});
export function isPdfInlineTarget(value:unknown):value is InlineTarget {
  return isInlinePosition(value) && Number.isSafeInteger(value.revision);
}
type InlineTextRun = Pick<PdfTextItemSnapshot, 'text'|'writingMode'|'fontName'|'fontSize'> & {
  editTarget: InlineTarget;
  textBlockStart?:number;
  editorAppearance?: Partial<Pick<NonNullable<PdfTextItemSnapshot['editorAppearance']>, 'fontName'|'color'|'bold'|'italic'|'spacing'>>;
};
const isTextRun = shape<InlineTextRun>({
  text,editTarget:isPdfInlineTarget,textBlockStart:optional(finite),writingMode:optional(finite),
  fontName:optional(text),fontSize:optional(finite),
  editorAppearance:optional(shape({fontName:optional(text),color:optional(numbers),bold:optional(flag),italic:optional(flag),spacing:optional(finite)})),
});
type PdfTextRunChange = Extract<PdfOperation,{operation:'replaceText'}> & {target:InlineTarget};
type BlockChange = Extract<PdfOperation,{operation:'setTextBlockGeometry'}> & {target:InlineTarget;text:string};
type AppendText = Pick<Extract<PdfOperation,{operation:'appendText'}>,'operation'|'pageNumber'|'text'|'x'|'y'|'boxWidth'|'boxHeight'>
  & {fontSize:number;documentId:string;revision:number};
export type PdfInlineTextChange = PdfTextRunChange | BlockChange | AppendText
  | {operation:'batch';pageNumber:number;edits:PdfTextRunChange[]};

const isLayoutRun = shape({
  text, x:optional(finite),y:optional(finite),width:optional(finite),height:optional(finite),
  transform:optional(numbers), advances:optional(isGlyphRun), writingMode:optional(finite),
  verticalGlyphs:optional(list(shape({start:finite,end:finite,points:isQuad}))),
  editTarget:optional(shape({nodeId:optional(text),documentId:optional(text),streamIndex:optional(finite),textOperandIndex:optional(finite)})),
  textBlockId:optional(text),textBlockStart:optional(finite),
});
const isLayoutBlock=shape({id:text,text});
export function pdfInlinePage(page: unknown) {
  return {
    textItems:isObject(page) && isList(page.textItems) ? page.textItems.filter(isLayoutRun) : [],
    textBlocks:isObject(page) && isList(page.textBlocks) ? page.textBlocks.filter(isLayoutBlock) : [],
  };
}
export type PdfInlinePage = ReturnType<typeof pdfInlinePage>;
type SurfacePoint = { x: number; y: number };
type SelectionLayout = { width:number; height:number; runs:readonly {item:PdfInlinePage['textItems'][number]; start:number}[] };
type CaretLine = { baseline:number; stops:{offset:number;x:number}[] };
type TextBlock = {
  text: string;
  start: SurfacePoint;
  end: SurfacePoint;
  bottom: SurfacePoint;
  lineHeight?: number;
  target: InlineTarget;
  runs?: InlineTextRun[];
  constrainedWidth?: boolean;
  preserveGlyphPositions?: boolean;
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
  sourcePage?: PdfInlinePage;
  layout?: (page:PdfInlinePage,text:string) => SelectionLayout | undefined;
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
  placeTools?:()=>void;
  projectedPage?: PdfInlinePage;
  projectedText?: string;
  verticalCaret?: { offset:number; line:number; x:number };
  offsetY?:number;
  previewRequest?: AbortController;
  previewFrame?: number;
  runs?: { source: InlineTextRun; text: string; prefix?:number; suffix?:number }[];
  flow:'inline'|'preserve-position';
  describe?:()=>void;
  beforeInput?: { start: number; end: number };
  composing: boolean;
  afterComposition?: PromiseWithResolvers<void>;
  pending?: Promise<void>;
  switching?: Promise<void|false>;
};

const nativeEditNotices = new Map<string, Caption>([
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

export function pdfNativeEditNotice(run?: Pick<PdfTextItemSnapshot, 'source'|'nativeEditRestriction'|'glyphOutlineStatus'> & {ocrBlock?:object}): Caption | undefined {
  if (!run || run.source === 'ocr' || run.ocrBlock) return;
  return nativeEditNotices.get(run.nativeEditRestriction ?? '')
    ?? (run.glyphOutlineStatus === 'missing'
      ? ['此段的原字形轮廓无法可靠重建。', 'The original outlines for this text cannot be reproduced reliably.'] : undefined);
}

export function editablePdfInlineRun(run: unknown): InlineTextRun | undefined {
  if (!isObject(run) || run.source==='ocr' || run.ocrBlock || run.glyphOutlineStatus==='not-painted'
    || pdfNativeEditNotice(run) || !isTextRun(run) || !run.text.length || /[\r\n]/u.test(run.text)) return;
  return run;
}

type NextImage = Required<Pick<PdfSelection, 'page'|'image'>>;
export type PdfChooseReplacementFont=(anchor:HTMLElement,draft:string,source:string,target:{target:InlineTarget;pageNumber:number;start:number;end:number},
  signal:AbortSignal,restore:()=>void)=>void;

// Keep the original run as the AST target. Nothing in the failing draft is
// committed while the font picker is open.
function replacementCandidate(edit:ActiveEdit) {
  const changed=edit.runs?.filter(item=>item.text!==item.source.text);
  if (changed && changed.length!==1) return;
  const run=changed?.[0]?.source ?? edit.run;
  const text=changed?.[0]?.text ?? edit.input.value;
  if(!run || !text || text.includes('\n') || !changed && run.text!==edit.original)return;
  let start=0,end=run.text.length,after=text.length;
  while(start<end && start<after && run.text[start]===text[start])start++;
  while(end>start && after>start && run.text[end-1]===text[after-1]){end--;after--}
  if(start===end) {
    if(start>0)start--;
    else {end++;after++}
  }
  if(start && /[\uDC00-\uDFFF]/u.test(run.text[start]??''))start--;
  if(/[\uDC00-\uDFFF]/u.test(run.text[end]??'')){end++;after++}
  return {text:text.slice(start,after),font:run.fontName??'',target:{target:run.editTarget,pageNumber:edit.pageNumber,start,end}};
}

export function createPdfInlineTextEditor(options: {
  chooseReplacementFont?:PdfChooseReplacementFont;
  probe:(change:PdfInlineTextChange,signal:AbortSignal)=>Promise<void>;
  signal: AbortSignal;
  label: string;
  local:(caption:Caption)=>string;
  context?:PdfContext;
  refresh:()=>void;
  draftChanged?:(dirty:boolean)=>void;
  style:(run:InlineTextRun)=>void;
  displayUnit: ()=>'pt'|'mm';
  viewport: HTMLElement;
  afterPointer: (event:PointerEvent)=>NextImage|undefined;
  edit: (change: PdfInlineTextChange, next?:NextImage) => Promise<void>;
  project: (change: PdfInlineTextChange, signal: AbortSignal) => Promise<{ canvas:HTMLCanvasElement; page:PdfInlinePage }>;
}) {
  const { signal, label, viewport, edit: apply, project } = options;
  let active: ActiveEdit | undefined;
  let opening = 0;

  function stopPreview(edit: ActiveEdit): void {
    edit.previewRequest?.abort();
    if (edit.previewFrame !== undefined) cancelAnimationFrame(edit.previewFrame);
    delete edit.previewFrame;
  }

  function close(edit: ActiveEdit): void {
    if (active === edit) {
      active = undefined;
      options.draftChanged?.(false);
      options.context?.draft.replaceChildren();
      options.context?.finish.replaceChildren();
      if (!signal.aborted) options.refresh();
    }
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
    delete edit.beforeInput;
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
      // Bound the change by the original selection, even if the replacement
      // shares a prefix or suffix with it. Keep subsequent edits in that range.
      pos.run.prefix=Math.min(pos.run.prefix ?? left,left);
      const suffix=pos.run.text.length-right;
      pos.run.suffix=Math.min(pos.run.suffix ?? suffix,suffix);
      pos.run.text = pos.run.text.slice(0, left) + (pos === owner ? inserted : '') + pos.run.text.slice(right);
    }
  }

  function appendChange(addition:TextAddition,pageNumber:number,text:string): AppendText {
    const { x, y, fontSize, boxWidth, boxHeight, documentId, revision } = addition;
    return { operation:'appendText',pageNumber,x,y,fontSize,...optionalField('boxWidth',boxWidth),
      ...optionalField('boxHeight',boxHeight),documentId,revision,text };
  }

  function change(edit: ActiveEdit): PdfInlineTextChange {
    const text = edit.input.value;
    if (edit.addition) return appendChange(edit.addition,edit.pageNumber,text);
    if (edit.runs) {
      syncRuns(edit);
      if (edit.block?.preserveGlyphPositions && edit.flow==='inline') {
        return {operation:'setTextBlockGeometry',pageNumber:edit.pageNumber,target:edit.block.target,text,
          ...(edit.offsetY ? {dy:edit.offsetY} : {})};
      }
      if (edit.block && (edit.block.constrainedWidth || text.includes('\n') || edit.original.includes('\n'))) {
        return {operation:'setTextBlockGeometry',pageNumber:edit.pageNumber,target:edit.block.target,text,
          runTexts:edit.runs.map(run=>run.text),...(edit.offsetY ? {dy:edit.offsetY} : {})};
      }
      const edits: PdfTextRunChange[] = edit.runs.filter(run => run.text !== run.source.text).map(run => {
        const command={operation:'replaceText' as const,pageNumber:edit.pageNumber,target:run.source.editTarget,flow:edit.flow};
        if (edit.flow==='inline') return {...command,text:run.text};
        const start=run.prefix ?? 0;
        const suffix=run.suffix ?? 0;
        return {...command,replacements:[{start,end:run.source.text.length-suffix,text:run.text.slice(start,run.text.length-suffix)}]};
      });
      return { operation: 'batch', pageNumber: edit.pageNumber, edits };
    }
    const block = edit.block;
    const useBlock = block && (block.text !== edit.run.text || text.includes('\n') || block.constrainedWidth);
    if (useBlock) return {operation:'setTextBlockGeometry',pageNumber:edit.pageNumber,target:block.target,text,
      ...(edit.offsetY ? {dy:edit.offsetY} : {})};
    return {operation:'replaceText',pageNumber:edit.pageNumber,target:edit.run.editTarget,text};
  }

  function fallback(edit: ActiveEdit, message: string): void {
    edit.preview?.remove();
    delete edit.preview;
    edit.frame.dataset.pdfUnprojected = '';
    edit.error.textContent = message;
    edit.error.hidden = false;
    edit.describe?.();
  }

  const isChanged = (edit: ActiveEdit) => edit.runs
    ? edit.runs.some(run => run.text !== run.source.text) : edit.input.value !== edit.original;

  function currentLayout(edit:ActiveEdit): SelectionLayout | undefined {
    const text=edit.input.value;
    const page = text===edit.original ? edit.sourcePage : text===edit.projectedText ? edit.projectedPage : undefined;
    if (page && !edit.composing) return edit.layout?.(page,text);
    return undefined;
  }

  const graphemes=new Intl.Segmenter(undefined,{granularity:'grapheme'});
  function caretLines(layout:SelectionLayout,text:string): CaretLine[] {
    const matrix=layout.runs[0]?.item.transform;
    if (!matrix || matrix[0]===undefined || matrix[1]===undefined) return [];
    const magnitude=Math.hypot(matrix[0],matrix[1]);
    if (!magnitude) return [];
    const along=matrix[0]/magnitude, up=matrix[1]/magnitude;
    const boundaries=new Set([text.length,...[...graphemes.segment(text)].map(part=>part.index)]);
    const lines:CaretLine[]=[];
    for (const {item,start} of layout.runs) {
      if (!item.advances?.length) continue;
      const x=Number(item.x),y=Number(item.y),width=Number(item.width);
      if (![x,y,width].every(Number.isFinite)) continue;
      const baseline=y*along-x*up, origin=x*along+y*up;
      const last=lines.at(-1);
      const line=last && Math.abs(last.baseline-baseline)<.1 ? last : {baseline,stops:[]};
      if (line!==last) lines.push(line);
      const total=item.advances.reduce((sum,[,advance])=>sum+advance,0);
      if (!(total>0)) continue;
      let offset=start, advance=0;
      if (boundaries.has(offset)) line.stops.push({offset,x:origin});
      for (const [character,pitch] of item.advances) {
        offset+=character.length;
        advance+=pitch;
        if (boundaries.has(offset)) line.stops.push({offset,x:origin+advance*width/total});
      }
    }
    return lines.filter(line=>line.stops.length>0);
  }

  // Use PDF advances for mouse selection too. A textarea has only one CSS
  // font and cannot hit test a line made from several transformed runs.
  function bindProjectedPointer(edit:ActiveEdit):void {
    const {input,surface}=edit;
    const listener={signal:edit.events.signal};
    let drag:{pointer:number;anchor:number}|undefined;
    function offset(event:MouseEvent):number|undefined {
      if(edit.composing || edit.run?.writingMode===1)return;
      const layout=currentLayout(edit);
      const matrix=layout?.runs[0]?.item.transform;
      if(!layout || !isMatrix(matrix))return;
      const [a,b]=matrix, norm=Math.hypot(a,b);
      if(!norm)return;
      const lines=caretLines(layout,input.value);
      if(!lines.length || !surface.offsetWidth || !surface.offsetHeight)return;
      const bounds=surface.getBoundingClientRect();
      const view=new DOMMatrixReadOnly(getComputedStyle(surface).transform);
      const point=new DOMPoint(event.clientX-bounds.left-bounds.width/2,event.clientY-bounds.top-bounds.height/2,0,0)
        .matrixTransform(view.inverse());
      const x=(.5+point.x/surface.offsetWidth)*layout.width,y=(.5-point.y/surface.offsetHeight)*layout.height;
      const position=(x*a+y*b)/norm,baseline=(y*a-x*b)/norm;
      const line=lines.reduce((best,line)=>Math.abs(line.baseline-baseline)<Math.abs(best.baseline-baseline)?line:best);
      return line.stops.reduce((best,stop)=>Math.abs(stop.x-position)<Math.abs(best.x-position)?stop:best).offset;
    }
    const control:HTMLElement=input;
    control.addEventListener('pointerdown',event=>{
      if(event.button!==0 || event.ctrlKey || event.metaKey || event.detail>1)return;
      const start=offset(event);
      if(start===undefined)return;
      event.preventDefault();
      input.focus({preventScroll:true});
      const anchor=event.shiftKey ? (input.selectionDirection==='backward'?input.selectionEnd:input.selectionStart) ?? start : start;
      drag={pointer:event.pointerId,anchor};
      input.setSelectionRange(Math.min(anchor,start),Math.max(anchor,start),start<anchor?'backward':'forward');
      input.setPointerCapture(event.pointerId);
    },listener);
    control.addEventListener('pointermove',event=>{
      if(drag?.pointer!==event.pointerId || !event.buttons)return;
      const at=offset(event);
      if(at===undefined)return;
      const {anchor}=drag;
      input.setSelectionRange(Math.min(anchor,at),Math.max(anchor,at),at<anchor?'backward':'forward');
    },listener);
    control.addEventListener('lostpointercapture',()=>{drag=undefined},listener);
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
    const line=saved?.line ?? lines.findIndex(({stops})=>offset>=itemAt(stops, 0).offset && offset<=itemAt(stops, stops.length-1).offset);
    if (line<0) return false;
    const stops=itemAt(lines, line).stops;
    const position=stops.find(stop=>stop.offset>=offset) ?? itemAt(stops, stops.length-1);
    let destination=position;
    const vertical=event.key==='ArrowUp' || event.key==='ArrowDown';
    if (vertical) {
      const next=Math.max(0,Math.min(lines.length-1,line+(event.key==='ArrowDown' ? 1 : -1)));
      const goal=saved?.x ?? position.x;
      const candidates=itemAt(lines, next).stops;
      destination=next===line ? position
        : candidates.reduce((near,stop)=>Math.abs(stop.x-goal)<Math.abs(near.x-goal) ? stop : near);
      edit.verticalCaret={offset:destination.offset,line:next,x:goal};
    } else {
      destination=itemAt(stops, event.key==='Home' ? 0 : stops.length-1);
      delete edit.verticalCaret;
    }
    const anchor=event.shiftKey ? direction==='backward' ? end : start : destination.offset;
    edit.input.setSelectionRange(Math.min(anchor,destination.offset),Math.max(anchor,destination.offset),
      anchor>destination.offset ? 'backward' : 'forward');
    paintSelection(edit);
    return true;
  }

  function paintSelection(edit: ActiveEdit): void {
    edit.describe?.();
    edit.placeTools?.();
    const input = edit.input;
    const start = input.selectionStart, end = input.selectionEnd;
    const projectCaret=start===end && !edit.composing;
    const layout = start!==null && end!==null && (start<end || projectCaret) ? currentLayout(edit) : undefined;
    edit.selectionPaint?.remove();
    delete edit.selectionPaint;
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
      if(item.writingMode===1 && item.verticalGlyphs) {
        for(const glyph of item.verticalGlyphs) {
          const {start:first,end:last,points}=glyph;
          const [x1,y1,x2,y2,x3,y3,x4,y4]=points;
          if(projectCaret) {
            const leading=start===offset+first;
            if(!leading && (start!==offset+last || last!==item.text.length))continue;
            const line=document.createElementNS(namespace,'line');
            line.classList.add('pdf-inline-caret');
            line.setAttribute('vector-effect','non-scaling-stroke');
            line.setAttribute('x1',String(leading?x1:x3));
            line.setAttribute('y1',String(layout.height-(leading?y1:y3)));
            line.setAttribute('x2',String(leading?x2:x4));
            line.setAttribute('y2',String(layout.height-(leading?y2:y4)));
            layer.append(line);
          } else if(start<offset+last && end>offset+first) {
            const shape=document.createElementNS(namespace,'polygon');
            shape.setAttribute('points',[x1+','+(layout.height-y1),x2+','+(layout.height-y2),
              x3+','+(layout.height-y3),x4+','+(layout.height-y4)].join(' '));
            layer.append(shape);
          }
        }
        continue;
      }
      if (projectCaret && start>=offset && start<=offset+item.text.length) {
        const quad=pdfTextMarkupQuad(item,0,item.text.length);
        const advances=item.advances ?? [];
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
          const from=itemAt(quad, index), to=itemAt(quad, index+1);
          line.setAttribute('x'+label,String(from.x+(to.x-from.x)*ratio));
          line.setAttribute('y'+label,String(layout.height-from.y-(to.y-from.y)*ratio));
        }
        layer.append(line);
        break;
      }
      if (offset>=end || offset+item.text.length<=start) continue;
      const quad=pdfTextMarkupQuad(item,Math.max(0,start-offset),Math.min(item.text.length,end-offset));
      if (!quad) continue;
      const shape=document.createElementNS(namespace,'polygon');
      shape.setAttribute('points',[0,1,3,2].map(index=>itemAt(quad, index).x+','+(layout.height-itemAt(quad, index).y)).join(' '));
      layer.append(shape);
    }
    if (!layer.childElementCount) return;
    edit.selectionPaint=layer;
    edit.surface.append(layer);
    edit.frame.setAttribute(projectCaret ? 'data-pdf-projected-caret' : 'data-pdf-projected-selection','');
  }

  function updatePreview(edit: ActiveEdit): void {
    if (active===edit) options.draftChanged?.(isChanged(edit));
    stopPreview(edit);
    paintSelection(edit);
    if (!isChanged(edit)) {
      if(edit.run?.writingMode===1)edit.frame.style.height=edit.anchor.style.height;
      edit.preview?.remove();
      delete edit.preview;
      delete edit.frame.dataset.pdfUnprojected;
      return;
    }
    edit.previewFrame = requestAnimationFrame(async () => {
      delete edit.previewFrame;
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
        if(edit.addition && !edit.addition.boxWidth) {
          const layout=currentLayout(edit);
          const width=Math.max(edit.addition.fontSize*1.3,...(layout?.runs.map(({item})=>Number(item.width)||0)??[]));
          edit.frame.style.inlineSize=(width+2)/(edit.pageWidth||1)*100+'%';
        }
        if(edit.run?.writingMode===1) {
          const layout=currentLayout(edit);
          const item=layout?.runs[0]?.item;
          if(layout && item?.verticalGlyphs){
            let top=-Infinity,bottom=Infinity;
            for(const glyph of item.verticalGlyphs){
              const [,y1,,y2,,y3,,y4]=glyph.points;
              top=Math.max(top,y1,y2,y3,y4);
              bottom=Math.min(bottom,y1,y2,y3,y4);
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

  function commit(next?:NextImage): Promise<void> {
    const edit = active;
    if (!edit) return Promise.resolve();
    if (edit.composing) {
      const untilConfirmed = edit.afterComposition ??= Promise.withResolvers<void>();
      return untilConfirmed.promise.then(() => active === edit ? commit(next) : undefined);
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
      await apply(draft,next);
    }).then(() => close(edit), (error: unknown) => {
      if (active === edit) {
        delete edit.pending;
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

  function beforeComment():Promise<void|false> {
    const edit=active;
    if (!edit || edit.pending) return edit?.pending ?? Promise.resolve();
    if (edit.switching) return edit.switching;
    if (edit.composing) {
      const wait=edit.afterComposition ??= Promise.withResolvers<void>();
      return wait.promise.then(()=>active===edit ? beforeComment() : false as const);
    }
    syncRuns(edit);
    if (!isChanged(edit)) return commit();
    const {input}=edit;
    const start=input.selectionStart,end=input.selectionEnd,direction=input.selectionDirection;
    const title=options.local(['切换到批注前，如何处理正文草稿？','What should happen to the text draft before commenting?']);
    const dialog=element('dialog','editor-close-dialog pdf-draft-switch');
    dialog.setAttribute('aria-label',title);
    const actions=element('div','actions');
    const back=button(options.local(['取消切换','Keep editing']),()=>dialog.close('stay'));
    const discard=button(options.local(['放弃改字并切换','Discard and switch']),()=>dialog.close('discard'));
    const apply=button(options.local(['应用改字并切换','Apply and switch']),()=>dialog.close('apply'),undefined,'primary-button');
    actions.append(back,discard,apply);
    dialog.append(element('strong','',title),actions);
    const choice=Promise.withResolvers<string>();
    const dismiss=()=>choice.resolve('stay');
    dialog.addEventListener('close',()=>choice.resolve(dialog.returnValue),{once:true});
    edit.events.signal.addEventListener('abort',dismiss,{once:true});
    document.body.append(dialog);
    edit.switching=choice.promise.then(result=>{
      if (dialog.open) dialog.close();
      dialog.remove();
      edit.events.signal.removeEventListener('abort',dismiss);
      delete edit.switching;
      if (signal.aborted || active!==edit) return false as const;
      if (result==='apply') return commit();
      if (result==='discard') return cancel();
      input.focus({preventScroll:true});
      input.setSelectionRange(start,end,direction??undefined);
      return false as const;
    });
    dialog.showModal();
    return edit.switching;
  }

  function symbolPicker(edit:ActiveEdit) {
    if (edit.pending || edit.composing || active!==edit) return;
    const {input}=edit;
    const {local}=options;
    const start=input.selectionStart??0,end=input.selectionEnd??start;
    let before=0;
    const owner=edit.runs?.find(part=>{
      if(before+part.text.length>start)return true;
      before+=part.text.length;return false;
    })?.source ?? edit.runs?.at(-1)?.source ?? edit.run;
    const dialog=element('dialog','pdf-scan-preview pdf-symbol-dialog');
    const caption=local(['插入符号','Insert symbol']);
    dialog.setAttribute('aria-label',caption);
    const header=element('header');
    header.append(element('strong','',caption),button(local(['取消','Cancel']),()=>dialog.close(),'x'));
    const choices=element('div','pdf-symbol-choices');
    const status=element('p','muted',local(['请选择要检查的符号','Select a symbol to check coverage']));
    status.setAttribute('role','status');
    const face=String(owner?.fontName??'Helvetica');
    let selected='',pending:AbortController|undefined;
    const insert=button(caption,()=>{
      if(insert.disabled || !selected || active!==edit)return;
      dialog.close(selected);
    },undefined,'primary-button');
    insert.disabled=true;
    for(const mark of ['°','±','×','÷','©','®','€','§','£','µ','¶','•','→','✓','☃','中']) {
      const item=button(mark,()=>{
        pending?.abort();
        const task=pending=new AbortController();
        selected=mark;
        insert.disabled=true;
        for (const child of choices.children)child.setAttribute('aria-pressed',String(child===item));
        const code=mark.codePointAt(0);
        if(code===undefined)return;
        const point='U+'+code.toString(16).toUpperCase().padStart(4,'0');
        status.textContent=face+' · '+point+' …';
        const check:PdfInlineTextChange=edit.addition
          ? appendChange(edit.addition,edit.pageNumber,mark)
          : {operation:'replaceText',pageNumber:edit.pageNumber,target:(owner ?? edit.run).editTarget,text:mark};
        void options.probe(check,task.signal).then(()=>{
          if(task.signal.aborted)return;
          status.textContent=face+' · '+point+' · '+local(['可用','Available']);
          insert.disabled=false;
        }, (error: unknown) => {
          if(!task.signal.aborted)status.textContent=face+' · '+point+' · '+(error instanceof Error?error.message:String(error));
        });
      });
      item.setAttribute('aria-pressed','false');
      choices.append(item);
    }
    const close=()=>dialog.close();
    edit.events.signal.addEventListener('abort',close,{once:true});
    dialog.addEventListener('close',()=>{
      pending?.abort();
      edit.events.signal.removeEventListener('abort',close);
      dialog.remove();
      if(active!==edit || edit.events.signal.aborted)return;
      input.focus({preventScroll:true});
      input.setSelectionRange(start,end);
      if(dialog.returnValue && dialog.returnValue===selected && !insert.disabled) {
        edit.beforeInput={start,end};
        input.setRangeText(selected,start,end,'end');
        input.dispatchEvent(new InputEvent('input',{inputType:'insertText',data:selected,bubbles:true}));
      }
    },{once:true});
    dialog.append(header,choices,status,insert);
    document.body.append(dialog);dialog.showModal();
  }
  function mountControls(edit:ActiveEdit):void {
    const {context,local}=options;
    if (!context) return;
    const {input}=edit;
    const focus=()=>input.focus({preventScroll:true});
    const caption=element('span','pdf-context-range');
    const feedback=element('span');
    feedback.setAttribute('role','alert');
    const flow=element('select');
    flow.setAttribute('aria-label',local(['文字排法','Text flow']));
    flow.append(new Option(local(['整行续排','Reflow line']),'inline'),new Option(local(['保留邻字位置','Keep adjacent positions']),'preserve-position'));
    flow.value=edit.flow;
    flow.addEventListener('change',()=>{
      edit.flow=flow.value==='preserve-position' ? 'preserve-position' : 'inline';
      edit.error.hidden=true;
      input.removeAttribute('aria-invalid');
      delete edit.projectedText;
      updatePreview(edit);
      focus();
    });
    const apply=button(local(['应用改字','Apply text']),receive,undefined,'pdf-context-apply');
    const discard=button(local(['放弃改字','Discard text']),()=>{ if (!edit.pending) cancel() });
    const replaceFont=button(local(['为草稿选择替换字体','Choose font for draft']),()=>{
      const patch=replacementCandidate(edit);
      if(!patch || !options.chooseReplacementFont)return;
      options.chooseReplacementFont(replaceFont,patch.text,patch.font,patch.target,edit.events.signal,focus);
    });
    replaceFont.hidden=true;
    const lineStatus=element('span','pdf-draft-lines');
    const lift=element('input');
    const liftCaption=local(['整块上移（页面单位）','Raise block (page units)']);
    const liftLabel=element('label','pdf-inline-offset',liftCaption);
    lift.type='number';lift.step='1';lift.value='0';lift.setAttribute('aria-label',liftCaption);
    liftLabel.append(lift);
    lift.addEventListener('input',()=>{
      if(!Number.isFinite(lift.valueAsNumber))return;
      edit.offsetY=lift.valueAsNumber;
      delete edit.projectedText;
      edit.error.hidden=true;
      input.removeAttribute('aria-invalid');
      updatePreview(edit);
    });
    lift.addEventListener('change',()=>{if(!Number.isFinite(lift.valueAsNumber))lift.value=String(edit.offsetY??0)});
    const symbols=button(local(['插入符号','Insert symbol']),()=>symbolPicker(edit),'omega');
    if(edit.runs?.length)mountRangeTools(edit,flow,symbols);
    context.finish.replaceChildren(apply,discard);
    context.draft.replaceChildren(flow,symbols,lineStatus,liftLabel,feedback,replaceFont,caption);
    options.refresh();
    let last=edit.run;
    edit.describe=()=>{
      if(active!==edit) return;
      const start=input.selectionStart ?? 0,end=input.selectionEnd ?? start;
      let offset=0;
      const runs=edit.runs?.map(run=>{
        const first=offset;
        offset+=run.text.length;
        return {...run,first,last:offset};
      });
      const owner=runs?.find(pos=>pos.first<=start && start<pos.last) ?? runs?.findLast(pos=>pos.first<start && start<=pos.last);
      const source=owner?.source ?? edit.run;
      if (source && source!==last) { last=source;options.style(source) }
      const block=!!edit.block?.constrainedWidth || edit.original.includes('\n') || input.value.includes('\n');
      flow.hidden=!runs || block;
      liftLabel.hidden=!block || !edit.block;
      if(liftLabel.hidden){delete edit.offsetY;lift.value='0'}
      lineStatus.hidden=!block;
      if(block) {
        const manual=input.value.split('\n').length-1;
        const layout=currentLayout(edit);
        const wraps=layout ? Math.max(0,caretLines(layout,input.value).length-manual-1) : undefined;
        lineStatus.textContent=local(['手动换行 '+manual,'Line breaks '+manual])+
          (wraps===undefined?'':' · '+local(['自动折行 '+wraps,'Soft wraps '+wraps]));
      }
      if(block) { edit.flow='inline';flow.value=edit.flow }
      edit.frame.dataset.pdfFlow=edit.flow;
      const changed=input.value.slice(start,end) || owner?.text || input.value;
      const range=changed.length>25 ? changed.slice(0,24)+'…' : changed;
      const tail=runs?.filter(r=>r.first>=end && r!==owner).map(run=>run.text).join('').trim();
      const movement=tail ? (edit.flow==='inline' ? local(['跟随移动','Follows edit']) : local(['固定位置','Fixed']))+' «'+tail.slice(0,28)+'»' : '';
      const style=source ? pdfRunCaption(source,local) : edit.addition?.fontSize+' pt';
      caption.textContent=[range && local(['编辑','Editing'])+' «'+range+'»',movement,style].filter(Boolean).join('  ·  ');
      feedback.hidden=edit.error.hidden;
      const patch=!edit.error.hidden && !block && options.chooseReplacementFont ? replacementCandidate(edit) : undefined;
      replaceFont.hidden=!patch || !patch.text;
      symbols.disabled=!!edit.pending || edit.composing;
      feedback.textContent=edit.error.hidden ? '' : (edit.error.textContent??'')+(patch
        ? ' · '+local(['原文字范围 ','Original range '])+(patch.target.start+1)+'–'+patch.target.end+' → «'+patch.text.slice(0,25)+'»' : '');
      apply.disabled=!!edit.pending || !edit.error.hidden;
      discard.disabled=!!edit.pending;
    };
  }

  function mountRangeTools(edit:ActiveEdit,flow:HTMLSelectElement,symbols:HTMLButtonElement):void {
    const {input,events:{signal}}=edit;
    const strip=element('div','pdf-inline-selection-tools');
    strip.setAttribute('role','toolbar');
    strip.setAttribute('aria-label',options.local(['选中文字的排法','Selected text flow']));
    const switchTo=(value:ActiveEdit['flow'])=>{
      if(active!==edit || edit.pending || edit.composing || flow.hidden || value===edit.flow)return;
      flow.value=value;
      flow.dispatchEvent(new Event('change'));
    };
    const inline=button(options.local(['整行续排','Reflow line']),()=>switchTo('inline'),'wrap-text');
    const fixed=button(options.local(['保留邻字位置','Keep adjacent positions']),()=>switchTo('preserve-position'),'pin');
    const replace=button(options.local(['用符号替换选文','Replace selection with a symbol']),()=>symbols.click(),'omega');
    strip.append(inline,fixed,replace);
    strip.addEventListener('pointerdown',event=>event.preventDefault(),{signal});
    strip.addEventListener('keydown',event=>{
      if(event.key==='Escape') {
        event.preventDefault();
        input.focus({preventScroll:true});
      }
    },{signal});
    let frame=0;
    const place=()=>{
      frame=0;
      if(active!==edit || edit.pending || edit.composing || flow.hidden || !edit.error.hidden ||
          (document.activeElement!==input && !strip.contains(document.activeElement)))return strip.remove();
      const ranges=Array.from(edit.selectionPaint?.querySelectorAll('polygon')??[],polygon=>polygon.getBoundingClientRect());
      if(!ranges.length)return strip.remove();
      inline.setAttribute('aria-pressed',String(flow.value==='inline'));
      fixed.setAttribute('aria-pressed',String(flow.value==='preserve-position'));
      if(!strip.isConnected)document.body.append(strip);
      if(!placePdfTextTools(strip,viewport,ranges))strip.remove();
    };
    const schedule=()=>{if(!frame && !signal.aborted)frame=requestAnimationFrame(place)};
    edit.placeTools=schedule;
    strip.addEventListener('focusout',schedule,{signal});
    viewport.addEventListener('scroll',schedule,{passive:true,signal});
    const resize=new ResizeObserver(schedule);
    resize.observe(viewport);
    resize.observe(edit.surface);
    signal.addEventListener('abort',()=>{
      cancelAnimationFrame(frame);
      resize.disconnect();
      strip.remove();
    },{once:true});
  }

  function mountBoxTools(edit:ActiveEdit,dimensions:HTMLElement):void {
    const stage=edit.surface.closest<HTMLElement>('.pdf-stage');
    if (!stage) return;
    const strip=element('div','pdf-box-tools');
    strip.setAttribute('role','toolbar');
    strip.setAttribute('aria-label',options.local(['正文框操作','Text box tools']));
    const save=button(options.local(['应用正文框','Apply text box']),receive,'check');
    const discard=button(options.local(['取消正文框','Cancel text box']),()=>{if(!edit.pending)cancel()},'x');
    strip.append(dimensions,save,discard);
    strip.addEventListener('mousedown',event=>event.preventDefault());
    strip.addEventListener('click',event=>event.stopPropagation());
    stage.append(strip);
    const {signal}=edit.events;
    const position=()=>{
      const box=edit.input.getBoundingClientRect(),page=stage.getBoundingClientRect(),view=viewport.getBoundingClientRect();
      const left=Math.max(page.left,view.left)+4,right=Math.min(page.right,view.left+viewport.clientWidth)-4;
      const top=Math.max(page.top,view.top)+4,bottom=Math.min(page.bottom,view.top+viewport.clientHeight)-4;
      const width=strip.offsetWidth,height=strip.offsetHeight;
      strip.style.visibility='hidden';
      if (box.right<left || box.left>right || box.bottom<top || box.top>bottom) return;
      const x=Math.max(left,Math.min(box.left,right-width)),y=Math.max(top,Math.min(box.top,bottom-height));
      const candidates=[[x,box.top-height-10],[x,box.bottom+10],[box.right+10,y],[box.left-width-10,y]] as const;
      const obstacles=Array.from(stage.querySelectorAll('.pdf-text-block-transform-handle, .pdf-inline-caret'),node=>node.getBoundingClientRect());
      const placement=candidates.find(([a,b])=>a>=left && a+width<=right && b>=top && b+height<=bottom
        && !obstacles.some(r=>a<r.right+3 && a+width>r.left-3 && b<r.bottom+3 && b+height>r.top-3));
      if(!placement)return;
      strip.style.left=placement[0]-page.left+'px';
      strip.style.top=placement[1]-page.top+'px';
      strip.style.visibility='visible';
    };
    const resize=new ResizeObserver(position);
    for(const node of [viewport,stage,edit.input,strip])resize.observe(node);
    viewport.addEventListener('scroll',position,{signal,passive:true});
    signal.addEventListener('abort',()=>{resize.disconnect();strip.remove()},{once:true});
    position();
  }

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
    const appearance = entry.run?.editorAppearance;
    if (appearance) {
      const family = appearance.fontName?.replace(/^[A-Z]{6}\+/u,'') ?? '';
      if (family.startsWith('Times')) frame.style.fontFamily = '"Times New Roman",Times,serif';
      else if (family.startsWith('Courier')) frame.style.fontFamily = '"Courier New",Courier,monospace';
      else if (family.startsWith('Helvetica')) frame.style.fontFamily = 'Helvetica,Arial,sans-serif';
      else if (family) frame.style.fontFamily = JSON.stringify(family) + ',sans-serif';
      frame.style.fontWeight = appearance.bold===true ? '700' : '400';
      frame.style.fontStyle = appearance.italic===true ? 'italic' : 'normal';
      const color = appearance.color;
      if (color?.length===3) {
        frame.style.setProperty('--pdf-inline-ink', 'rgb(' + color.map(channel=>Math.round(channel*255)).join(',') + ')');
      }
      if (appearance.spacing!==undefined) {
        const size = entry.run?.fontSize ?? 0;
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
      flow:entry.block?.preserveGlyphPositions && entry.block.runs?.length ? 'preserve-position' : 'inline',
      ...optionalField('runs', entry.block?.runs?.map(source => ({ source, text: source.text }))) };
    active = edit;
    frame.append(input, error);
    if (entry.addition?.boxWidth) frame.dataset.pdfFixedWidth='';
    for (const name of ['pointerdown', 'pointermove', 'pointerup', 'click', 'dblclick', 'contextmenu', 'cut', 'copy', 'paste']) {
      frame.addEventListener(name, event => event.stopPropagation(), listener);
    }
    // A tab press can blur the native editor and end composition with the
    // unfinished spelling. Keep that spelling out of the PDF and preserve
    // any text that was already confirmed before the composition began.
    let composition:{value:string;start:number;end:number;switching:boolean}|undefined;
    input.addEventListener('compositionstart', () => {
      composition={value:input.value,start:input.selectionStart ?? 0,end:input.selectionEnd ?? 0,switching:false};
      edit.composing=true;
      stopPreview(edit);
      paintSelection(edit);
    },listener);
    document.addEventListener('pointerdown', event => {
      if (!composition || event.button!==0 || !(event.target instanceof Element)) return;
      composition.switching=!!event.target.closest('[data-view="document"] .tab:not([data-active="true"]) .title');
    },{...listener,capture:true});
    input.addEventListener('compositionend', () => {
      edit.composing = false;
      const prior=composition;
      composition=undefined;
      if (prior?.switching) {
        input.value=prior.value;
        input.setSelectionRange(prior.start,prior.end);
      }
      setOptionalField(edit, 'beforeInput', prior && {start:prior.start,end:prior.end});
      syncRuns(edit);
      const waiting = edit.afterComposition;
      delete edit.afterComposition;
      waiting?.resolve();
      updatePreview(edit);
    }, listener);
    input.addEventListener('input', () => {
      delete edit.verticalCaret;
      if (edit.composing) {
        paintSelection(edit);
        return;
      }
      syncRuns(edit);
      edit.error.hidden = true;
      input.removeAttribute('aria-invalid');
      updatePreview(edit);
    }, listener);
    input.addEventListener('selectionchange',()=>paintSelection(edit),listener);
    input.addEventListener('focus',()=>paintSelection(edit),listener);
    input.addEventListener('blur',()=>paintSelection(edit),listener);
    input.addEventListener('pointerdown',()=>{ delete edit.verticalCaret },listener);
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
      if (event.key==='ArrowLeft' || event.key==='ArrowRight') delete edit.verticalCaret;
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
    if(dimensions)mountBoxTools(edit,dimensions);
    input.focus({ preventScroll: true });
    input.setSelectionRange(entry.start, entry.end);
    bindProjectedPointer(edit);
    mountControls(edit);
    paintSelection(edit);
  }

  viewport.addEventListener('pointerdown', event => {
    if (event.target instanceof Element && event.target.closest('.pdf-box-tools')) return;
    if (active && event.target instanceof Node && !active.frame.contains(event.target)) {
      void commit(options.afterPointer(event)).catch(()=>{});
    }
  }, { capture: true, signal });
  signal.addEventListener('abort', cancel, { once: true });
  return { open, commit, cancel, beforeComment, hasEdit: () => active !== undefined, owns: (surface: HTMLElement) => active?.surface === surface };
}
