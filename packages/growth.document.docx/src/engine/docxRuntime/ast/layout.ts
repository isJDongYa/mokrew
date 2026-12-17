import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { storySource } from './wordStories.js';
import { findParagraphLocation } from './documentTree.js';
import { graphemePageEnd, splitsCharacter } from './textPositions.js';
import type { DocxReadAst } from './agentView.js';

type Point = { paragraphId: string; offset: number };
type Range = { start: Point; end: Point; backward?: boolean };
type Span = { paragraphId: string; start: number; end?: number; repeated?: boolean };
type LayoutBox = { top:number; right:number; bottom:number; left:number; notesHeight:number; bodyHeight:number;
  decisions: {reason:string; nodeId:string; column:number; available:number; required:number}[];
  objects: {id:string; x:number; y:number; width:number; height:number; anchorParagraph:string; behind:boolean;
    z:number; horizontal:string; vertical:string; locked:boolean; wrap:string; displacement:number}[] };

// The paper reporter is allowed to supply geometry, never alternative text
// or arbitrary object properties. Copy validated numbers into this snapshot.
function pageMetrics(input:LayoutBox) {
  const measure=(value:number)=>{
    if (!Number.isFinite(value) || Math.abs(value)>1e9) throw new Error('Word 布局量值无效');
    return value;
  };
  const name=(value:string)=>{
    if(typeof value!=='string'||value.length>512)throw new Error('Word 布局标识无效');
    return value;
  };
  if (!Array.isArray(input.decisions) || input.decisions.length>128 || !Array.isArray(input.objects) || input.objects.length>256)
    throw new Error('Word 布局记录无效');
  return {top:measure(input.top),right:measure(input.right),bottom:measure(input.bottom),left:measure(input.left),
    notesHeight:measure(input.notesHeight),bodyHeight:measure(input.bodyHeight),
    decisions:input.decisions.map(r=>({reason:name(r.reason),nodeId:name(r.nodeId),column:measure(r.column),
      available:measure(r.available),required:measure(r.required)})),
    objects:input.objects.map(o=>({id:name(o.id),anchorParagraph:name(o.anchorParagraph),x:measure(o.x),y:measure(o.y),
      width:measure(o.width),height:measure(o.height),behind:o.behind===true,z:measure(o.z),horizontal:name(o.horizontal),
      vertical:name(o.vertical),locked:o.locked===true,wrap:name(o.wrap),displacement:measure(o.displacement)}))};
}

type Page = { blank?:boolean; sectionPage?: number; sectionPages?:number; metrics?: LayoutBox; label: string; sectionId?:string; storyType?:string; width?:number; height?:number; spans: Span[] };
const clusters=new Intl.Segmenter(undefined,{granularity:'grapheme'});
type Glyph = {start:number;end:number;family:string;declared:string;source:string;baseline:number;ascent:number;descent:number;advance:number};
type Layout = { glyphs?:Glyph[]; key: string; complete:boolean; pages: Page[]; selection?: Range; environment: string; fingerprint: string; serial: number };
const layouts = new WeakMap<DocxReadAst, Layout>();
// Undo can restore the very same immutable root at a newer revision. Keep
// ordering even across an empty page list so a late callback cannot revive it.
const latest = new WeakMap<DocxReadAst, {key:string; serial:number; revision?:number}>();

// Layout has no document text. Its only authority is the order and offsets of
// rendered fragments. Dereference every fragment against the pinned AST on read.
export function rememberDocxLayout(ast: DocxReadAst, key: string, input: Record<string, unknown>) {
  const pages = input.pages as Page[];
  const complete = input.complete!==false;
  const selection = input.selection as Range | undefined;
  const environment = input.environment;
  const serial = Number(input.serial);
  const revision = typeof input.revision === 'number' && Number.isSafeInteger(input.revision) ? input.revision : undefined;
  const current = latest.get(ast);
  if (!key || !Number.isSafeInteger(serial) || serial < 0) return;
  if (current) {
    if (current.revision !== undefined && (revision === undefined || revision < current.revision)) return;
    if ((current.key === key || current.revision === revision) && current.serial >= serial) return;
  }
  if (!Array.isArray(pages) || typeof environment !== 'string' || environment.length > 256) return;
  if (!pages.length) {
    latest.set(ast, { key, serial, revision });
    layouts.delete(ast);
    return;
  }
  const bounded = (n: number) => Number.isSafeInteger(n) && n >= 0;
  const valid = (p: Point) => p && typeof p.paragraphId === 'string' && bounded(p.offset);
  if (selection && !(valid(selection.start) && valid(selection.end))) throw new Error('Word 选区位置无效');
  const normalized:Page[] = pages.map(page => {
    if (typeof page.label !== 'string' || !Array.isArray(page.spans)) throw new Error('Word 页面信息无效');
    const dimensions = Number.isFinite(page.width) && Number.isFinite(page.height) && page.width!>0 && page.height!>0
      ? { width:page.width, height:page.height } : {};
    if (page.storyType !== undefined && !['default','first','even'].includes(page.storyType))
      throw new Error('Word 页眉页脚类型无效');
    return { label: page.label, ...dimensions, ...(page.blank===true ? {blank:true}:{}), ...(page.metrics ? { metrics:pageMetrics(page.metrics) } : {}), ...(page.storyType ? {storyType:page.storyType} : {}), ...(typeof page.sectionId==='string' ? {sectionId:page.sectionId} : {}),
      spans: page.spans.map(({ paragraphId, start, end, repeated }: Span) => {
      if (typeof paragraphId !== 'string' || !bounded(start) || end !== undefined && (!bounded(end) || end < start))
        throw new Error('Word 分页片段无效');
      return { paragraphId, start, end, repeated: repeated === true };
    }) };
  });
  const counts=new Map<string,number>();
  for (const page of normalized) if (page.sectionId) {
    page.sectionPage=(counts.get(page.sectionId) ?? 0)+1;
    counts.set(page.sectionId,page.sectionPage);
  }
  if (complete) for (const page of normalized) if (page.sectionId)page.sectionPages=counts.get(page.sectionId);
  const fingerprint = sha256Hex(Buffer.from(JSON.stringify([environment, normalized, complete])));
  const point = ({paragraphId,offset}:Point) => Object.freeze({paragraphId,offset});
  const range = selection && Object.freeze({start:point(selection.start),end:point(selection.end),backward:!!selection.backward});
  // Optional device observations never provide document content. Restrict
  // every cluster to one selected AST paragraph and validate both endpoints.
  const glyphs:Glyph[]=[];
  if (selection && selection.start.paragraphId===selection.end.paragraphId &&
      Array.isArray(input.glyphs)&&input.glyphs.length<=128) {
    const text=findParagraphLocation(ast.word.blocks,selection.start.paragraphId)?.paragraph.text;
    const segments=text&&clusters.segment(text);
    let expected=selection.start.offset;
    for (const g of input.glyphs as Glyph[]) {
      const cluster=segments&&g&&bounded(g.start)?segments.containing(g.start):undefined;
      if(!text||!g||!bounded(g.start)||!bounded(g.end)||g.start<expected||g.end<=g.start||g.end>selection.end.offset||g.end>text.length
        || !cluster||cluster.index!==g.start||cluster.segment.length!==g.end-g.start
        || [g.declared,g.family].some(value=>typeof value!=='string'||value.length>255)
        || !['declared','embedded','fallback','system','missing'].includes(g.source)
        || [g.baseline,g.ascent,g.descent,g.advance].some(v=>!Number.isFinite(v)||Math.abs(v)>1e5))continue;
      const {start,end,family,declared,source,baseline,ascent,descent,advance}=g;
      glyphs.push(Object.freeze({start,end,family,declared,source,baseline,ascent,descent,advance}));
      expected=end;
    }
  }
  latest.set(ast, { key, serial, revision });
  layouts.set(ast, { key, complete, ...(glyphs.length?{glyphs}:{}), pages: normalized, environment, fingerprint, serial,
    ...(range ? { selection:range } : {}) });
}

// Selection reports can change the serial without changing any page number.
// Only a changed page projection or an invalidation retires a contents plan.
export function docxPaginationVersion(ast: DocxReadAst) {
  const mark = latest.get(ast);
  if (!mark) return undefined;
  return JSON.stringify([mark.key, mark.revision, layouts.get(ast)?.fingerprint ?? mark.serial]);
}

export function matchingDocxLayout(ast:DocxReadAst,key:string) {
  const layout=layouts.get(ast);
  return layout?.key === key ? layout : undefined;
}

export function currentDocxLayout(ast: DocxReadAst, key?: string) {
  const layout = layouts.get(ast);
  if (!layout || layout.key !== key) throw Object.assign(new Error('当前 Word 版本没有可用的纸面布局，请等待重新分页'),
    {code:'docx-layout-unavailable',retryable:true});
  return layout;
}

// Page variants are selected by the paginator. Only the logical address comes
// from the layout. Resolve all content and relationships from this snapshot.
function pageStories(ast:DocxReadAst,page:Page) {
  const section = ast.word.sections.find(candidate=>candidate.id===page.sectionId);
  if (!section || !page.storyType) return {};
  const stories = [];
  for (const kind of ['header','footer'] as const) {
    const value = (kind === 'header' ? section.headers : section.footers)?.find(item=>item.type===page.storyType);
    if (!value) continue;
    const sourceSectionId=storySource(ast.word.sections,section.id,kind,page.storyType);
    stories.push({kind,sourceSectionId,storyId:'word:story:'+kind+':'+value.partPath,partPath:value.partPath,
      inherited:value.inherited===true,slot:page.storyType});
  }
  return {storyType:page.storyType,stories};
}

export function readDocxLayout(ast: DocxReadAst, layout: Layout, scope: 'page' | 'selection',
  page: number, offset: number, limit: number) {
  const selection = layout.selection;
  const selected = scope === 'selection';
  if (selected && !selection) throw new Error('当前纸面没有可读取的选区');
  if (!layout.complete && !selected && Number.isSafeInteger(page) && page>layout.pages.length)
    throw Object.assign(new Error('文稿仍在分页，请稍后重试。'),
      {code:'docx-pagination-pending',retryable:true,laidOutPages:layout.pages.length});
  if (!selected && (!Number.isSafeInteger(page) || page < 1 || page > layout.pages.length))
    throw Object.assign(new RangeError('Word 物理页码超出范围'),{code:'docx-page-out-of-range'});
  const pages = selected ? layout.pages : [layout.pages[page - 1]!];
  const items = [];
  let active = !selected, finished = false, count = 0, nextOffset: number | undefined;
  outer: for (const [i, sheet] of pages.entries()) {
    for (const span of sheet.spans) {
      const { paragraphId } = span;
      if (selected && span.repeated) continue;
      const location = findParagraphLocation(ast.word.blocks, paragraphId);
      const paragraph = location?.paragraph;
      if (!paragraph) throw new Error('Word 分页锚点已失效');
      const text: string = paragraph.text;
      let start = span.start, end = span.end ?? text.length;
      if (end > text.length || start > end || splitsCharacter(text, start) || splitsCharacter(text, end))
        throw new Error('Word 分页片段与文稿版本不匹配');
      if (selected && selection) {
        if (!active && paragraphId === selection.start.paragraphId && selection.start.offset >= start && selection.start.offset <= end) {
          // The boundary belongs to the continuation when the selection
          // extends into that fragment. Do not emit an empty prior-page hit.
          if (selection.start.offset === end && end < text.length
            && (selection.end.paragraphId !== paragraphId || selection.end.offset !== end)) continue;
          active = true;
          start = selection.start.offset;
        }
        if (!active) continue;
        if (paragraphId === selection.end.paragraphId && selection.end.offset >= start && selection.end.offset <= end) {
          end = selection.end.offset;
          finished = true;
        }
      }
      if (splitsCharacter(text, start) || splitsCharacter(text, end)) throw new Error('Word 选区位于字符中间');
      // Long fragments are chunked in UTF-16 without losing their physical page.
      do {
        const stop = Math.min(end, graphemePageEnd(text, start, start + 1600));
        if (count++ >= offset) {
          if (items.length >= limit) { nextOffset = offset + items.length; break outer }
          items.push({ paragraphId, startOffset: start, endOffset: stop, text: text.slice(start, stop),
            ...(location?.cellId ? {tableId:location.tableId,rowId:location.rowId,cellId:location.cellId} : {}),
            physical: selected ? i + 1 : page, label: sheet.label, repeated: span.repeated });
        }
        start = stop;
      } while (start < end);
      if (finished) break outer;
    }
  }
  if (selected && nextOffset === undefined && !finished) throw new Error('Word 选区锚点已失效');
  return { offset, items, nextOffset, paginationComplete:layout.complete, laidOutPages:layout.pages.length,
    ...(layout.complete?{pageCount:layout.pages.length}:{}), environment: layout.environment,
    layoutId: layout.fingerprint, layoutSerial:layout.serial, offsetUnit: 'utf-16', interval: 'half-open',
    ...(selected&&layout.glyphs ? {glyphs:layout.glyphs,metricUnit:'css-px'} : {}),
    ...(selected ? { backward: !!selection?.backward, start:selection?.start, end:selection?.end } : { physical: page, label: pages[0]!.label, sectionId:pages[0]!.sectionId,
      sectionPage:pages[0]!.sectionPage, sectionPages:pages[0]!.sectionPages, blank:pages[0]!.blank===true,
      ...pageStories(ast,pages[0]!),
      ...(pages[0]!.metrics ? {metrics:pageMetrics(pages[0]!.metrics)} : {}),
      ...(pages[0]!.width ? {paper:{width:pages[0]!.width,height:pages[0]!.height,unit:'css-px'}} : {}) }) };
}
