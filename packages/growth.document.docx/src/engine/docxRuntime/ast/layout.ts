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
import { optionalField, isObject, itemAt, isList } from '@mokrew/contracts/field-values';
import { finite, shape, text, choice } from '@mokrew/contracts/response-checks';
import { wordPageFieldText } from '@mokrew/docx-shared/pagination';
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
function pageMetrics(input: LayoutBox | Record<string, unknown>) {
  const measure=(value:unknown)=>{
    if (!finite(value) || Math.abs(value)>1e9) throw new Error('Word 布局量值无效');
    return value;
  };
  const name=(value:unknown)=>{
    if(typeof value!=='string'||value.length>512)throw new Error('Word 布局标识无效');
    return value;
  };
  if (!isList(input.decisions) || input.decisions.length>128 || !isList(input.objects) || input.objects.length>256)
    throw new Error('Word 布局记录无效');
  return {
    top:measure(input.top), right:measure(input.right), bottom:measure(input.bottom), left:measure(input.left),
    notesHeight:measure(input.notesHeight), bodyHeight:measure(input.bodyHeight),
    decisions:input.decisions.map(r => {
      if (!isObject(r)) throw new Error('Word 布局记录无效');
      return { reason:name(r.reason), nodeId:name(r.nodeId), column:measure(r.column),
        available:measure(r.available), required:measure(r.required) };
    }),
    objects:input.objects.map(o => {
      if (!isObject(o)) throw new Error('Word 布局记录无效');
      return { id:name(o.id), anchorParagraph:name(o.anchorParagraph), x:measure(o.x), y:measure(o.y),
        width:measure(o.width), height:measure(o.height), behind:o.behind===true, z:measure(o.z),
        horizontal:name(o.horizontal), vertical:name(o.vertical), locked:o.locked===true,
        wrap:name(o.wrap), displacement:measure(o.displacement) };
    }),
  };
}

type Page = { blank?:boolean; sectionPage?: number; sectionPages?:number; metrics?: LayoutBox; label: string; sectionId?:string; storyType?:string; width?:number; height?:number; spans: Span[] };
const clusters=new Intl.Segmenter(undefined,{granularity:'grapheme'});
type Glyph = {start:number;end:number;family:string;declared:string;source:string;baseline:number;ascent:number;descent:number;advance:number};
const glyph = shape<Glyph>({start:finite, end:finite, family:text, declared:text, source:text,
  baseline:finite, ascent:finite, descent:finite, advance:finite});
const pointData = shape<Point>({paragraphId:text, offset:finite});
const storyType = choice('default','first','even');
type Layout = { viewId?:string; profile:string; purpose:'display'|'print'; paperOverride:boolean; missingFonts:boolean; glyphs?:Glyph[]; key: string; complete:boolean; pages: Page[]; selection?: Range; environment: string; fingerprint: string; serial: number };
type Publication = {key:string;serial:number;revision?:number;layout?:Layout;closed?:boolean;primary?:boolean};
type Views = { byId:Map<string,Publication>; active:string; revision?:number };
const layouts = new WeakMap<DocxReadAst, Views>();

function publication(ast:DocxReadAst,viewId?:string) {
  const views=layouts.get(ast);
  return views?.byId.get(viewId??views.active);
}

// A restored immutable root can reappear at a later revision. It has no
// current device measurements until the view republishes for that revision.
export function retireDocxLayouts(ast:DocxReadAst) {
  layouts.delete(ast);
}
export function closedDocxView(ast:DocxReadAst,viewId:string) {
  return publication(ast,viewId)?.closed===true;
}
export function latestDocxLayout(ast:DocxReadAst,viewId?:string,purpose?:'print'|'display') {
  const selected=publication(ast,viewId)?.layout;
  if (purpose==='print' && selected?.purpose==='display' && selected.viewId)
    return publication(ast,selected.viewId+'/print')?.layout;
  return selected;
}

// Layout has no document text. Its only authority is the order and offsets of
// rendered fragments. Dereference every fragment against the pinned AST on read.
export function rememberDocxLayout(ast: DocxReadAst, key: string, input: Record<string, unknown>) {
  const pages = input.pages;
  const complete = input.complete!==false;
  const reported = input.selection;
  const environment = input.environment;
  const serial = Number(input.serial);
  const revision = typeof input.revision === 'number' && Number.isSafeInteger(input.revision) ? input.revision : undefined;
  const viewId=input.viewId??'';
  if (typeof viewId!=='string'||viewId.length>512 || !viewId.trim() && input.viewId!==undefined)
    throw new Error('Word 视图标识无效');
  if (!key || !Number.isSafeInteger(serial) || serial < 0) return false;
  let views=layouts.get(ast);
  if (views?.revision!==undefined && (revision===undefined || revision<views.revision)) return false;
  if (!views || revision!==views.revision) views={byId:new Map<string, Publication>(),active:'',...optionalField('revision', revision)};
  const current = views.byId.get(viewId);
  if (current?.closed || current && (current.key===key || current.revision===revision) && current.serial>=serial)
    return false;
  if (!isList(pages) || typeof environment !== 'string' || environment.length > 256) return false;
  const foreground=!viewId||input.primary===true;
  const owner=views.byId.get(views.active);
  if (!viewId && owner && owner.serial>=serial) return false;
  if (!current && views.byId.size>=256) throw new Error('Word 同一修订的布局任务过多');
  const publish=(layout?:Layout)=>{
    const closed=input.close===true;
    views.byId.set(viewId,{key,serial,...optionalField('revision', revision),...optionalField('layout', layout),closed,primary:foreground});
    if (closed && views.active===viewId) {
      // A late close signal must not hide another view's live selection.
      views.active=[...views.byId].filter(([,v])=>v.primary && !v.closed && v.layout)
        .sort(([,a],[,b])=>b.serial-a.serial)[0]?.[0]??'';
    } else if (!closed && foreground && (!owner || serial>owner.serial)) views.active=viewId;
    layouts.set(ast,views);
    return true;
  };
  if (!pages.length || input.close===true) return publish();
  const profile=input.profile==='desktop'?'desktop':'standard';
  const purpose=input.purpose==='print'?'print':'display';
  const bounded = (n: unknown): n is number => finite(n) && Number.isSafeInteger(n) && n >= 0;
  const valid = (p: unknown): p is Point => pointData(p) && bounded(p.offset);
  let selection: Range | undefined;
  if (reported) {
    if (!isObject(reported) || !valid(reported.start) || !valid(reported.end)) throw new Error('Word 选区位置无效');
    selection = { start: reported.start, end: reported.end, backward: !!reported.backward };
  }
  const normalized:Page[] = pages.map(page => {
    if (!isObject(page) || typeof page.label !== 'string' || !isList(page.spans)) throw new Error('Word 页面信息无效');
    if (page.metrics && !isObject(page.metrics)) throw new Error('Word 布局记录无效');
    const dimensions = finite(page.width) && finite(page.height) && page.width>0 && page.height>0
      ? { width:page.width, height:page.height } : {};
    if (page.storyType !== undefined && !storyType(page.storyType))
      throw new Error('Word 页眉页脚类型无效');
    return { label: page.label, ...dimensions, ...(page.blank===true ? {blank:true}:{}), ...(isObject(page.metrics) ? { metrics:pageMetrics(page.metrics) } : {}), ...(page.storyType ? {storyType:page.storyType} : {}), ...(typeof page.sectionId==='string' ? {sectionId:page.sectionId} : {}),
      spans: page.spans.map(span => {
      if (!isObject(span)) throw new Error('Word 分页片段无效');
      const {paragraphId,start,end,repeated} = span;
      if (typeof paragraphId !== 'string' || !bounded(start) || end !== undefined && (!bounded(end) || end < start))
        throw new Error('Word 分页片段无效');
      return { paragraphId, start, ...optionalField('end', end), repeated: repeated === true };
    }) };
  });
  const counts=new Map<string,number>();
  for (const page of normalized) if (page.sectionId) {
    page.sectionPage=(counts.get(page.sectionId) ?? 0)+1;
    counts.set(page.sectionId,page.sectionPage);
  }
  if (complete) for (const page of normalized) {
    const count = page.sectionId ? counts.get(page.sectionId) : undefined;
    if (count !== undefined) page.sectionPages = count;
  }
  const point = ({paragraphId,offset}:Point) => Object.freeze({paragraphId,offset});
  const range = selection && Object.freeze({start:point(selection.start),end:point(selection.end),backward:!!selection.backward});
  // Optional device observations never provide document content. Restrict
  // every cluster to one selected AST paragraph and validate both endpoints.
  const glyphs:Glyph[]=[];
  if (selection && selection.start.paragraphId===selection.end.paragraphId &&
      isList(input.glyphs)&&input.glyphs.length<=128) {
    const text=findParagraphLocation(ast.word.blocks,selection.start.paragraphId)?.paragraph.text;
    const segments=text&&clusters.segment(text);
    let expected=selection.start.offset;
    for (const g of input.glyphs) {
      if (!glyph(g)) continue;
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
  const missingFonts=input.missingFonts===true||glyphs.some(g=>g.source==='missing'||g.source==='fallback');
  const paperOverride=purpose==='print' && input.paperOverride===true;
  const fingerprint = sha256Hex(Buffer.from(JSON.stringify([environment, profile, purpose, normalized, complete, missingFonts, paperOverride])));
  return publish({key,complete,...optionalField('viewId', viewId||undefined),profile,purpose,paperOverride,
    missingFonts, ...(glyphs.length?{glyphs}:{}), pages: normalized, environment, fingerprint, serial,
    ...(range ? { selection:range } : {}) });
}

// Selection reports can change the serial without changing any page number.
// Only a changed page projection or an invalidation retires a contents plan.
export function docxPaginationVersion(ast: DocxReadAst,viewId?:string) {
  const mark = publication(ast,viewId);
  if (!mark) return undefined;
  return JSON.stringify([mark.key, mark.revision, mark.layout?.fingerprint ?? mark.serial]);
}

export function matchingDocxLayout(ast:DocxReadAst,key:string,viewId?:string) {
  const layout=latestDocxLayout(ast,viewId);
  return layout?.key === key ? layout : undefined;
}

export function currentDocxLayout(ast: DocxReadAst, key?: string,viewId?:string) {
  const layout=latestDocxLayout(ast,viewId);
  if (!layout || layout.key !== key) throw Object.assign(new Error('当前 Word 版本没有可用的纸面布局，请等待重新分页'),
    {code:'docx-layout-unavailable',retryable:true});
  return layout;
}

// Page variants are selected by the paginator. Only the logical address comes
// from the layout. Resolve all content and relationships from this snapshot.
function pageStories(ast:DocxReadAst,page:Page,layout?:Layout,physical?:number) {
  const section = ast.word.sections.find(candidate=>candidate.id===page.sectionId);
  if (!section || !page.storyType) return {};
  const stories: { references?: { sectionId: string; slot: string; inherited: boolean }[] | undefined; shared?: boolean;
    scope?: string; pageInstance?: { physical: number | undefined; viewId: string | undefined; layoutId: string;
    storyId: string } | undefined; kind: 'header' | 'footer'; sourceSectionId: string | undefined; storyId: string;
    partPath: string; inherited: boolean; slot: string }[] = [];
  for (const kind of ['header','footer'] as const) {
    const value = (kind === 'header' ? section.headers : section.footers)?.find(item=>item.type===page.storyType);
    if (!value) continue;
    const sourceSectionId=storySource(ast.word.sections,section.id,kind,page.storyType);
    const storyId='word:story:'+kind+':'+value.partPath;
    const references=layout && ast.word.sections.flatMap(owner=>
      ((kind==='header'?owner.headers:owner.footers)??[]).filter(item=>item.partPath===value.partPath)
        .map(item=>({sectionId:owner.id,slot:item.type,inherited:item.inherited===true})));
    const shared=references && references.length>1;
    const scope=layout && shared ? sha256Hex(Buffer.from(JSON.stringify([layout.key,layout.viewId,
      layout.fingerprint,physical,storyId,page.storyType,sourceSectionId,references]))) : undefined;
    stories.push({kind,sourceSectionId,storyId,partPath:value.partPath,
      inherited:value.inherited===true,slot:page.storyType,
      ...(layout&&references?{references,...optionalField('shared', shared),...optionalField('scope', scope),
        pageInstance:{physical,viewId:layout.viewId,layoutId:layout.fingerprint,storyId}}:{})});
  }
  return {storyType:page.storyType,stories};
}

// An edit addressed to a displayed instance is bound to the current layout.
// Callers using a logical source address can continue to edit without a view.
export function checkDocxPageInstance(ast:DocxReadAst,command:import('../wordTypes.js').WordCommand<'word.editPageStory'>) {
  if (command.pageInstance===undefined) return;
  const instance=command.pageInstance;
  if(!isObject(instance) || typeof instance.physical!=='number' || !Number.isSafeInteger(instance.physical) || instance.physical<1 ||
      (instance.viewId!==undefined && typeof instance.viewId!=='string') || command.action!=='editRange')
    throw new Error('Word 页眉页脚显示实例无效');
  const layout=latestDocxLayout(ast,instance.viewId);
  const page=layout?.pages[instance.physical-1];
  const story=page && layout && pageStories(ast,page,layout,instance.physical).stories?.find(s=>s.kind===command.story);
  if (!story || !page || !layout || layout.fingerprint!==instance.layoutId ||
      story.storyId!==instance.storyId || story.slot!==command.type || command.sectionId!==page.sectionId)
    throw Object.assign(new Error('Word 页眉页脚显示实例已过期，请重新读取页码'),{code:'docx-story-instance-stale'});
  if(story.shared && command.confirmedScope!==story.scope)
    throw Object.assign(new Error('请先确认共享页眉页脚的影响范围'),{code:'docx-shared-story-confirmation'});
}

export function readDocxLayout(ast: DocxReadAst, layout: Layout, scope: 'page' | 'selection',
  page: number, offset: number, limit: number, bodyOnly=false) {
  const selection = layout.selection;
  const selected = scope === 'selection';
  if (selected && !selection) throw new Error('当前纸面没有可读取的选区');
  if (!layout.complete && !selected && Number.isSafeInteger(page) && page>layout.pages.length)
    throw Object.assign(new Error('文稿仍在分页，请稍后重试。'),
      {code:'docx-pagination-pending',retryable:true,laidOutPages:layout.pages.length});
  if (!selected && (!Number.isSafeInteger(page) || page < 1 || page > layout.pages.length))
    throw Object.assign(new RangeError('Word 物理页码超出范围'),{code:'docx-page-out-of-range'});
  const pages = selected ? layout.pages : [itemAt(layout.pages, page - 1)];
  const items: { physical: number; label: string; repeated: boolean | undefined; tableId?: string; rowId?: string;
    cellId?: string; paragraphId: string; startOffset: number; endOffset: number; text: string }[] = [];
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
            ...(location?.cellId ? {...optionalField('tableId', location.tableId),...optionalField('rowId', location.rowId),cellId:location.cellId} : {}),
            physical: selected ? i + 1 : page, label: sheet.label, repeated: span.repeated });
        }
        start = stop;
      } while (start < end);
      if (finished) break outer;
    }
  }
  if (selected && nextOffset === undefined && !finished) throw new Error('Word 选区锚点已失效');
  const sheet = pages[0];
  return { offset, items, nextOffset, paginationComplete:layout.complete, laidOutPages:layout.pages.length,
    ...(layout.complete?{pageCount:layout.pages.length}:{}), environment: layout.environment,
    ...(layout.viewId?{viewId:layout.viewId}:{}), ...(layout.missingFonts?{precision:'font-substitution'}:{}),
    layoutId: layout.fingerprint, layoutSerial:layout.serial, offsetUnit: 'utf-16', interval: 'half-open',
    ...(selected&&layout.glyphs ? {glyphs:layout.glyphs,metricUnit:'css-px'} : {}),
    ...(selected || !sheet ? { backward: !!selection?.backward, start:selection?.start, end:selection?.end } : { physical: page, label: sheet.label, sectionId:sheet.sectionId,
      sectionPage:sheet.sectionPage, sectionPages:sheet.sectionPages, blank:sheet.blank===true,
      ...(bodyOnly?{}:pageStories(ast,sheet,layout,page)),
      ...(sheet.metrics ? {metrics:pageMetrics(sheet.metrics)} : {}),
      ...(sheet.width ? {paper:{width:sheet.width,height:sheet.height,unit:'css-px'}} : {}) }) };
}

// A header field has a single cache in the AST and as many display values
// as there are page instances. Resolve its active source for this sheet only.
export function readDocxPageFields(ast:DocxReadAst,layout:Layout,physical:number,id:string|undefined,offset:number,limit:number) {
  const page=layout.pages[physical-1];
  if (!page) {
    if (!layout.complete) throw Object.assign(new Error('Word 文稿仍在分页'),{
      code:'docx-pagination-pending',laidOutPages:layout.pages.length,retryable:true});
    throw Object.assign(new RangeError('Word 物理页码超出范围'),{code:'docx-page-out-of-range'});
  }
  const section=ast.word.sections.findIndex(item=>item.id===page.sectionId);
  const uses=new Map((pageStories(ast,page).stories??[]).map(story=>[story.partPath,story]));
  const spans=new Map<string,Span[]>();
  for(const span of page.spans) {
    const group=spans.get(span.paragraphId)??[];
    group.push(span);
    spans.set(span.paragraphId,group);
  }
  const properties=ast.container.properties;
  const stable=layout.complete;
  const items: { storyId?: string; slot?: string; sourceSectionId?: string; reason: string; candidate?: string; id: string;
    sourcePartPath: string; paragraphId: string; instruction: string; cached: string; locked: boolean }[]=[];
  let total=0;
  for(const field of ast.word.fields??[]) {
    if (id!==undefined && id!==field.id) continue;
    if (typeof field.instruction!=='string'||typeof field.sourcePartPath!=='string'||typeof field.paragraphId!=='string') continue;
    const kind=/^\s*(PAGE|NUMPAGES|SECTION|SECTIONPAGES)\b/iu.exec(field.instruction)?.[1]?.toUpperCase();
    if (!kind) continue;
    const use=uses.get(field.sourcePartPath);
    if (!use) {
      if(field.sourcePartPath!==ast.container.documentPart)continue;
      const fragments=spans.get(field.paragraphId);
      if(!fragments)continue;
      const p=findParagraphLocation(ast.word.blocks,field.paragraphId)?.paragraph;
      let cursor=0,found=false;
      if (!p) continue;
    for(const run of p.runs) {
        if (run.fieldId===field.id && fragments.some(f=>cursor>=f.start &&
          (f.end===undefined||cursor<f.end || cursor===f.end&&cursor===p.text.length))) {
          found=true;
          break;
        }
        cursor+=run.text.length;
      }
      if(!found)continue;
    }
    if (total++<offset||items.length>=limit) continue;
    const raw=kind==='PAGE'?page.label:kind==='NUMPAGES'?layout.pages.length:
      section<0?undefined:kind==='SECTION'?section+1:page.sectionPages;
    const candidate=stable && raw!==undefined ? wordPageFieldText(field.instruction,String(raw)):undefined;
    items.push({id:field.id,sourcePartPath:field.sourcePartPath,paragraphId:field.paragraphId,
      instruction:field.rawInstruction??field.instruction,cached:field.result,locked:field.locked===true,
      ...(candidate!==undefined?{candidate}:{}),
      reason:field.locked?'field-locked':!stable?'pending-pagination':layout.missingFonts?'font-substitution':
        candidate===undefined?'source-unavailable':use?'shared-instance':'calculated',
      ...(use?{storyId:use.storyId,slot:use.slot,...optionalField('sourceSectionId', use.sourceSectionId)}:{})});
  }
  return {physical,label:page.label,sectionId:page.sectionId,laidOutPages:layout.pages.length,
    ...(layout.complete?{pageCount:layout.pages.length}:{}),storedPageCount:properties?.extended?.Pages,
    layoutId:layout.fingerprint,viewId:layout.viewId,environment:layout.environment,stable,
    ...(layout.missingFonts?{precision:'font-substitution'}:{}),
    offset,items,total,...(offset+items.length<total?{nextOffset:offset+items.length}:{})};
}
