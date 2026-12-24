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
import { projectedPdfEdit, type PdfEdit } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { omitUndefined, itemAt, isList, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { selectMatch, waitForDocumentMatch } from '@mokrew/document/ui/document-search';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element, updateIconButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPdfFindReplace, type PdfReplacementMatch } from './pdf-find-replace.js';
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import type { mountPdfReader } from './pdf-reader.js';
import { createPdfSearchPane, type PdfSearchResults } from './pdf-search-pane.js';

type Position = {query:string;index:number};
type Replacement = Position & {
  id:string; revision:number; page:number; run:number; start:number;
  end:number; original:string; after:string;
};
export type PdfSearchState = {
  search?: PdfSearchResults;
  pendingMatch?: Position;
  pane: ReturnType<ReturnType<typeof createPdfSearchPane>['state']>;
};
type SearchContext = {
  app: Workbench;
  documentRoot: HTMLElement;
  find: HTMLInputElement;
  lifetime: AbortSignal;
  readonly document?: { id:string; revision:number; mode:string } | undefined;
  readonly signal?: AbortSignal | undefined;
  readonly snapshot: Fields;
  readonly reader?: Pick<NonNullable<ReturnType<typeof mountPdfReader>>, 'searchRange' | 'searchMatches' | 'jumpToSearch'> | undefined;
  found: (query:string) => void;
  openPage: (page:number) => void;
  read: (fields:Fields, signal?:AbortSignal) => Promise<{document:{id:string; revision:number};content:Fields}>;
  apply: (edit:PdfEdit) => Promise<void>;
};

export function createPdfSearch(context: SearchContext) {
  const { app, documentRoot, find, lifetime, openPage, read:get } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  let searchTick = 0;
  let pdfFindAnchor: HTMLElement | undefined;
  let pdfMatchSelection: Range | undefined;
  let pdfSearch: PdfSearchResults | undefined;
  let replacingMatch: Replacement | undefined;
  let pendingPdfMatch: Position | undefined;
  let pdfSearchController: AbortController | undefined;
  const pdfSearchSource = element('span', 'document-search-source muted');
  pdfSearchSource.setAttribute('role', 'status');
  pdfSearchSource.hidden = true;
  const pdfFindNavigation = element('div','pdf-find-navigation');
  const pdfFindCount = element('span','pdf-find-count');
  pdfFindCount.setAttribute('role','status');
  const pdfPreviousMatch = button(local(['上一处匹配','Previous match']),()=>app.act(()=>stepPdfSearch(find.value,-1)),'chevron-left');
  const pdfNextMatch = button(local(['下一处匹配','Next match']),()=>app.act(()=>stepPdfSearch(find.value,1)),'chevron-right');
  pdfFindNavigation.hidden=true;
  const clearPdfFindButton=button(local(['清除 PDF 查找','Clear PDF search']),()=>{
    clearPdfSearch(true);
    (find.isConnected ? find : pdfFindAnchor)?.focus({preventScroll:true});
  },'x');
  pdfFindNavigation.append(pdfFindCount,pdfPreviousMatch,pdfNextMatch,clearPdfFindButton);
  const pdfResults = createPdfSearchPane(local,{
    changed:query=>{find.value=query;clearPdfSearch()},
    find:(query,direction)=>app.act(()=>stepPdfSearch(query,direction)),
    move:(result,index)=>{
      if(pdfSearch===result)app.act(()=>locatePdfMatch(result,index,++searchTick,context.signal));
    },
    restore:()=>{
      const active=documentRoot.querySelector<HTMLElement>('.pdf-inline-text-input,.pdf-free-text-editor textarea');
      (active ?? documentRoot).focus({preventScroll:true});
    },
    replace:startPdfFindReplace,
    label:page=>text(list(context.snapshot.pageLabels).find(entry=>entry.pageNumber===page)?.label),
  });

  documentRoot.addEventListener('click', () => {
    if (!pdfResults.root.hidden) pdfResults.pageClicked();
  }, {signal:lifetime});
  find.addEventListener('keydown', event => {
    if (event.isComposing || event.key!=='Escape' || pdfFindNavigation.hidden) return;
    event.preventDefault();
    event.stopPropagation();
    clearPdfSearch(true);
  }, {signal:lifetime});
  find.addEventListener('input', () => {
    pdfResults.setQuery(find.value);
    clearPdfSearch();
  }, {signal:lifetime});

  function openPdfResults(anchor:HTMLElement):void {
    pdfFindAnchor=anchor;
    pdfResults.open(find.value,pdfSearch,true);
  }
  function clearPdfSearch(resetInput = false, invalidate = true): void {
    if (invalidate) {searchTick++;pdfSearchController?.abort();pendingPdfMatch=undefined}
    if (resetInput) { find.value='';pdfResults.setQuery('') }
    pdfResults.render();
    if (pdfMatchSelection && window.getSelection()?.rangeCount && window.getSelection()?.getRangeAt(0)===pdfMatchSelection) {
      window.getSelection()?.removeAllRanges();
    }
    pdfMatchSelection=undefined;
    pdfSearch=undefined;
    context.reader?.searchMatches([],-1);
    pdfFindNavigation.hidden=pdfSearchSource.hidden=true;
  }
  async function readPdfMatches(query:string,serial:number,signal?:AbortSignal): Promise<typeof pdfSearch> {
    if (pdfSearch?.query===query) return pdfSearch;
    clearPdfSearch(false,false);
    pdfFindNavigation.hidden=false;
    pdfFindCount.textContent='…';
    pdfNextMatch.disabled=pdfPreviousMatch.disabled=true;
    const revision=context.document?.revision;
    pdfSearchController?.abort();
    const current=new AbortController();
    pdfSearchController=current;
    const cancel=AbortSignal.any([lifetime,current.signal,...(signal?[signal]:[])]);
    const result=await get({view:'search-matches',query,...pdfResults.options()},cancel).catch((error: unknown) =>{
      if(!cancel.aborted)throw error;
      return undefined;
    });
    if(!result||cancel.aborted)return;
    if (serial!==searchTick || lifetime.aborted || context.document?.id!==result.document.id ||
        result.document.revision!==revision || context.document?.revision!==revision) return;
    const matches=list(result.content.matches);
    const partial=isList(result.content.unreadable) && result.content.unreadable.length>0;
    pdfSearch={query,matches,index:-1,partial,truncated:result.content.truncated===true};
    pdfResults.open(query,pdfSearch);
    pdfNextMatch.disabled=pdfPreviousMatch.disabled=matches.length<2;
    pdfFindCount.textContent=String(matches.length)+(pdfSearch.truncated?'+':'');
    if (!matches.length) app.alert(partial ? local(['可读页面中未匹配，部分页面无法搜索','No matches on readable pages. Some pages could not be searched.']) : app.tr('noMatch'));
    else context.reader?.searchMatches(matches,-1);
    return pdfSearch;
  }
  async function stepPdfSearch(value: string, direction:number): Promise<void> {
    const query=value.trim();
    if (!query || !context.document || lifetime.aborted) return;
    const serial=++searchTick;
    const signal=context.signal;
    const result=await readPdfMatches(query,serial,signal);
    if (!result?.matches.length || serial!==searchTick || signal?.aborted || lifetime.aborted) return;
    const total=result.matches.length;
    const index=result.index<0 ? direction<0 ? total-1 : 0 : (result.index+direction+total)%total;
    await locatePdfMatch(result,index,serial,signal);
  }
  function startPdfFindReplace():void {
    if (!context.document || context.document.mode!=='edit' || context.snapshot.pdfLegacyPageReorderOnly===true || window.document.querySelector('.pdf-find-replace[open]')) return;
    const active=pdfSearch && pdfSearch.query===find.value.trim() && pdfSearch.index>=0 ? pdfSearch.index : undefined;
    const flags=pdfResults.options();
    const replacement=(commands:Fields[])=>commands.length===1?itemAt(commands, 0):{operation:'batch',edits:commands};
    openPdfFindReplace(app,find.value,lifetime,{
      ...(active !== undefined && { active }),
      async find(query,signal) {
        const revision=context.document?.revision;
        if (revision===undefined) throw new Error(local(['PDF 已关闭','The PDF is closed']));
        const {content,document:source}=await get({view:'search-matches',query,...flags},signal);
        if (source.revision!==revision || context.document?.revision!==revision)
          throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
        const matches:PdfReplacementMatch[]=[];
        find.value=query;
        if(pdfSearch?.query!==query) { clearPdfSearch();pdfResults.setQuery(query) }
        let loaded=0,runs:Fields[]=[];
        for(const entry of list(content.matches)) {
          signal.throwIfAborted();
          if (matches.length===200) return {revision,matches,truncated:true};
          const page=number(entry.page);
          if(page!==loaded) {
            const result=await get({page},signal);
            if (result.document.revision!==revision) throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
            loaded=page;
            runs=list(list(result.content.pages)[0]?.textItems);
          }
          if(!isBox(entry.range))continue;
          const [from,start,to,end]=entry.range;
          const run=runs[from] ?? {};
          const source=text(run.text), target=obj(run.editTarget);
          const limitation=pdfNativeEditNotice(run);
          const notice=entry.source==='ocr' || run.source==='ocr' || run.ocrBlock ? local(['识别文字 · 可在扫描与 OCR 中更正。',
            'Recognized text · Edit it in Scan and OCR.']) : limitation ? local(limitation)
            : from!==to ? local(['跨文字段 · 请在页内编辑。','Across text runs · Edit on page.'])
            : Object.keys(target).length && source.slice(start,end).toLowerCase().replace(/\s+/gu,' ')===query.toLowerCase().replace(/\s+/gu,' ')
              ? '' : local(['只读文字 · 可在阅读查找中定位。','Read-only text · Locate it using Find.']);
          matches.push({page,...(notice ? {notice} : {target}),text:from===to ? source : query,
            start:from===to ? start : 0,end:from===to ? end : query.length});
        }
        return {revision,matches,truncated:content.truncated===true};
      },
      async preview(revision,commands,signal) {
        const edit=replacement(commands);
        const {content}=await get({view:'pdf-edit-plan',edit,revision},signal);
        if (context.document?.revision!==revision || !content.canCompile || !content.textImpact)
          throw new Error(local(['无法核对字形变化，请重新预览。','Cannot verify glyph positions. Preview the changes again.']));
        return obj(content.textImpact);
      },
      async apply(revision,commands,current) {
        if (context.document?.revision!==revision || context.document.mode!=='edit') throw new Error(local(['PDF 已变动，请重新预览','The PDF changed. Preview the replacements again.']));
        const hit = active !== undefined && active === pdfSearch?.index ? pdfSearch.matches[active] : undefined;
        const range = hit?.range;
        const match = current?.match;
        const replaced = current && match && pdfSearch && hit && hit.page === match.page && isBox(range)
          && range[0] === range[2] && range[1] === match.start && range[3] === match.end
          ? {id:context.document.id,revision,query:pdfSearch.query,index:pdfSearch.index,
            page:match.page,run:number(range[0]),start:match.start,end:match.end,
            original:match.text.slice(match.start,match.end),after:current.after} : undefined;
        replacingMatch = replaced;
        try { await context.apply(projectedPdfEdit(replacement(commands))); }
        finally { if (replacingMatch === replaced) replacingMatch = undefined; }
      },
    });
  }

  function labelPdfMatch(result: PdfSearchResults, index:number): void {
    const hit=itemAt(result.matches, index);
    pdfResults.mark(result);
    pdfFindCount.textContent=(index+1)+' / '+result.matches.length+(result.truncated?'+':'');
    pdfSearchSource.hidden = false;
    pdfSearchSource.dataset.textSource = text(hit.source) || 'native';
    pdfSearchSource.textContent = local(hit.source === 'ocr' ? ['识别文字', 'Recognized text']
      : hit.source === 'mixed' ? ['识别及原生文字', 'Recognized and native text'] : ['原生文字', 'Native text']);
    if (result.partial) pdfSearchSource.textContent += ' · ' + local(['已跳过无法读取的页面', 'Unreadable pages skipped']);
  }
  async function locatePdfMatch(result: PdfSearchResults, index:number, serial:number, signal?:AbortSignal): Promise<void> {
    const page = number(result.matches[index]?.page);
    result.index=index;
    context.found(result.query);
    labelPdfMatch(result,index);
    context.reader?.searchMatches(result.matches,index);
    context.reader?.jumpToSearch(page);
    const active=()=>serial===searchTick && !signal?.aborted && !lifetime.aborted;
    const range=await waitForDocumentMatch(()=>context.reader?.searchRange(page),active,2200);
    if (range && active()) selectMatch(pdfMatchSelection=range, openPage);
  }
  function show(result:PdfSearchResults) {
    pdfFindNavigation.hidden=false;
    pdfNextMatch.disabled=pdfPreviousMatch.disabled=result.matches.length<2;
    context.reader?.searchMatches(result.matches,result.index);
    if(result.index>=0)labelPdfMatch(result,result.index);
    else pdfFindCount.textContent=String(result.matches.length)+(result.truncated?'+':'');
  }
  async function rerun(position:Position,signal:AbortSignal,replaced?:Replacement):Promise<boolean> {
    const serial=++searchTick;
    const result=await readPdfMatches(position.query,serial,signal);
    if (lifetime.aborted || signal.aborted || serial!==searchTick) return false;
    pendingPdfMatch=undefined;
    if (result && replaced) {
      const {page,run,start,end,original,after}=replaced;
      const summary=local(['已替换 · 第 '+page+' 页 · 片段 '+(run+1)+' · 字符 '+(start+1)+'–'+end,
        'Replaced · Page '+page+' · Run '+(run+1)+' · Characters '+(start+1)+'–'+end]);
      pdfResults.replaced(summary+'\n'+original+' → '+(after || local(['已删除','Removed'])));
      // The inserted string can itself contain the query. Skip its whole
      // span before considering the next hit, then wrap at the end.
      const next=result.matches.findIndex(hit=>{
        if(hit.page!==page)return number(hit.page)>page;
        const range=hit.range;
        return isBox(range)&&(range[0]>run||range[0]===run&&range[1]>=start+after.length);
      });
      if(result.matches.length)await locatePdfMatch(result,Math.max(0,next),serial,signal);
    } else if (result) {
      result.index=Math.min(result.matches.length-1,position.index);
      show(result);
    }
    return true;
  }
  // Reader replacement drops the old DOM ranges. Retain the user's query and
  // ordinal, then bind new ranges only to the replacement AST projection.
  function refresh(signal:AbortSignal) {
    const position=pdfResults.root.hidden ? undefined :
      pdfSearch ? {query:pdfSearch.query,index:pdfSearch.index} : pendingPdfMatch;
    const replaced = replacingMatch && context.document?.id === replacingMatch.id &&
      context.document.revision === replacingMatch.revision + 1 && position?.query === replacingMatch.query &&
      position.index === replacingMatch.index ? replacingMatch : undefined;
    if (pdfSearch || !pdfFindNavigation.hidden) clearPdfSearch();
    pendingPdfMatch=position;
    if(position) queueMicrotask(()=>{
      if(lifetime.aborted || signal.aborted || position!==pendingPdfMatch ||
         pdfResults.root.hidden || find.value.trim()!==position.query) return;
      app.act(async()=>{ await rerun(position,signal,replaced) });
    });
  }
  async function restore(state:PdfSearchState,sameRevision:boolean,signal:AbortSignal) {
    find.value=state.pane.query;
    pdfSearch=sameRevision?state.search:undefined;
    pdfResults.restore(state.pane,pdfSearch);
    if(pdfSearch)show(pdfSearch);
    else {
      const position=state.search ?? state.pendingMatch;
      if(position && position.query===state.pane.query.trim() && !state.pane.hidden) {
        pendingPdfMatch={query:position.query,index:position.index};
        return rerun(pendingPdfMatch,signal);
      }
    }
    return true;
  }
  function relabel(redraw:()=>void) {
    updateIconButton(pdfPreviousMatch,local(['上一处匹配','Previous match']),'chevron-left');
    updateIconButton(pdfNextMatch,local(['下一处匹配','Next match']),'chevron-right');
    updateIconButton(clearPdfFindButton,local(['清除 PDF 查找','Clear PDF search']),'x');
    const previous=pdfSearch;
    redraw();
    if (previous) {
      pendingPdfMatch=undefined;
      pdfSearch=previous;
      pdfResults.render(previous);
      show(previous);
    }
  }
  return {
    root:pdfResults.root, navigation:pdfFindNavigation, source:pdfSearchSource,
    open:openPdfResults, replace:startPdfFindReplace, step:stepPdfSearch, editable:pdfResults.editable,
    capture:():PdfSearchState=>(omitUndefined({pane:pdfResults.state(),search:pdfSearch,pendingMatch:pendingPdfMatch})),
    refresh, restore, relabel,
  };
}
