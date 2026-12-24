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
import { isBox } from '@mokrew/contracts/pdf-values';
import { button, element, field, icon, input } from '@mokrew/workbench/ui/elements';
import { isList, numeric, object, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { pdfAnnotationColor, pdfAnnotationUpdateOperation, pdfEditableAnnotation } from './office-pdf-annotations.js';

export type PdfReviewDisplay={query:string;order:'page'|'time'|'author';collapsed?:Set<number>;replyDrafts?:Map<string,{author:string;text:string}>};
export function pdfReviewStates(index:Fields[]) {
  return new Map(index.flatMap(item=>item.stateModel==='Review' && typeof item.inReplyToRef==='string'
    ? [[item.inReplyToRef,stringValue(item.state)] as const] : []));
}
const annotationIcons:Record<string,string>={Text:'sticky-note',FreeText:'text-cursor-input',Highlight:'highlighter',
  Underline:'underline',Squiggly:'waves',StrikeOut:'strikethrough',FileAttachment:'paperclip',Stamp:'stamp',
  Square:'square',Circle:'circle',Line:'slash',Ink:'pen-tool'};
function reviewTime(item:Fields):number {
  const parsed=object(item.reviewDate);
  if (parsed.state) return typeof parsed.epochMs==='number' ? parsed.epochMs : NaN;
  const raw=stringValue(item.modifiedAt ?? item.createdAt);
  const parts=/^D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?(Z|[+-]\d{2}(?:'?\d{2})?'?)?$/u.exec(raw);
  if (!parts) return Date.parse(raw);
  const [,year,month='01',day='01',hour='00',minute='00',second='00',zone='Z']=parts;
  const offset=zone.replaceAll("'",'').replace(/^([+-]\d{2})(\d{2})?$/u,(_,hours:string,minutes:string|undefined)=>hours+':'+(minutes ?? '00'));
  return Date.parse(`${year}-${month}-${day}T${hour}:${minute}:${second}${offset}`);
}
export function pdfReviewAnnotations(index: Fields[], author='',display?:PdfReviewDisplay): Fields[] {
  const query=display?.query.trim().normalize('NFKC').toLocaleLowerCase();
  const replacements=new Set(index.filter(item=>item.subtype==='Caret' && item.intent==='Replace').map(item=>item.ref));
  const rows=index.filter(item=>!(item.subtype==='StrikeOut' && item.intent==='StrikeOutTextEdit' && item.replyType==='Group'
    && item.inReplyToRef && replacements.has(item.inReplyToRef)) && item.screenVisible!==false && !(numeric(item.flags)&(2|32)) && !item.stateModel
    && (!author || stringValue(item.title)===author) && (!query || [item.title,item.contents,item.subtype].some(value=>
      stringValue(value).normalize('NFKC').toLocaleLowerCase().includes(query))));
  const page=(left:Fields,right:Fields)=>numeric(left.pageNumber)-numeric(right.pageNumber);
  if (display?.order==='time') {
    const rank=(item:Fields)=>{const time=reviewTime(item);return Number.isFinite(time) ? time : -Infinity};
    return rows.sort((left,right)=>rank(right)-rank(left) || page(left,right));
  }
  if (display?.order==='author') return rows.sort((left,right)=>stringValue(left.title).localeCompare(stringValue(right.title)) || page(left,right));
  return rows.sort(page);
}

export function mountPdfReview(app: Workbench, target: HTMLElement, index: Fields[], selected: string, author: string,
  filter: (author: string) => void, show: (annotation: Fields) => void, download: (id: string, name: string) => Promise<void>,
  expanded: Set<string>, refresh: () => void, display:PdfReviewDisplay, visibility:{hidden:boolean;toggle:()=>Promise<void>;excerpt?:(item:Fields)=>string|undefined}, batch?: {
    revisionKey:string;
    selection:Set<string>;
    changed:()=>void;
    apply:(commands:Fields[])=>Promise<void>;
  }) {
  const panel = element('div', 'pdf-review-list');
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const authors = [...new Set(pdfReviewAnnotations(index).map(item => stringValue(item.title)).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const select = element('select');
  select.setAttribute('aria-label', local('筛选作者', 'Filter by author'));
  select.append(new Option(local('全部作者', 'All authors'), ''), ...authors.map(name => new Option(name, name)));
  select.value = author;
  select.addEventListener('change', () => {
    // A keyboard selection can originate while the page disclosure still owns focus.
    if (document.activeElement instanceof HTMLElement && panel.contains(document.activeElement)) document.activeElement.blur();
    filter(select.value);
  });
  const order=element('select');
  order.setAttribute('aria-label',local('批注排序','Sort annotations'));
  order.append(new Option(local('按页','By page'),'page'),new Option(local('按时间','By time'),'time'),
    new Option(local('按作者','By author'),'author'));
  order.value=display.order;
  const query=input(local('搜索批注','Search annotations'),display.query,'search');
  const filters=element('div','pdf-review-filters');
  filters.append(field(local('作者','Author'),select),field(local('排序','Sort'),order),query);
  const visibilityButton=button(visibility.hidden ? local('恢复页上批注','Show page annotations')
    : local('临时隐藏页上批注','Temporarily hide page annotations'),()=>app.act(async()=>{
      visibilityButton.disabled=true;
      try { await visibility.toggle() }
      finally { visibilityButton.disabled=false }
    }),visibility.hidden?'eye-off':'eye');
  visibilityButton.dataset.pdfReviewHidden=String(visibility.hidden);
  visibilityButton.setAttribute('aria-pressed',String(visibility.hidden));
  const clearFilters=button(local('清除批注筛选','Clear comment filters'),()=>{
    display.query=query.value='';
    if(selected){
      const picked=index.find(item=>item.id===selected);
      if(picked)display.collapsed?.delete(numeric(picked.pageNumber));
    }
    if (document.activeElement instanceof HTMLElement && panel.contains(document.activeElement)) document.activeElement.blur();
    if(author)filter('');
    else drawRows();
  });
  const excluded=element('p','muted pdf-review-excluded');
  excluded.setAttribute('role','status');
  filters.append(visibilityButton,excluded,clearFilters);
  panel.append(filters);
  const states=pdfReviewStates(index);
  const list = element('div', 'pdf-review-items');
  let visible:Fields[]=[];
  const batchItems=()=>visible.filter(item=>rendered.has(stringValue(item.id)) && batch?.selection.has(stringValue(item.id)) && pdfEditableAnnotation(item)
    && !['Link','Popup','Redact','Widget'].includes(stringValue(item.subtype)));
  const appearanceItems=(items:Fields[])=>items.filter(item=>item.subtype!=='FileAttachment' && pdfAnnotationUpdateOperation(stringValue(item.subtype)));
  const colorValues=(items:Fields[])=>new Set(appearanceItems(items).map(item=>pdfAnnotationColor(item.color)));
  const batchBar=element('div','pdf-review-batch');
  const batchStatus=element('span');
  batchStatus.setAttribute('role','status');
  const forItem=(item:Fields,operation:string,rest:Fields={})=>({
    operation,annotationId:item.id,pageNumber:item.pageNumber,...rest,
  });
  const replyAt=(item:Fields,values:Fields):Fields=>{
    const box=item.rect;
    if(!isBox(box))throw new TypeError(local('无效的批注位置','Invalid annotation position'));
    return {operation:'addReplyAnnotation',pageNumber:item.pageNumber,parentAnnotationId:item.id,
      replyType:'R',x:box[2]+4,y:box[1],width:22,height:22,...values};
  };
  function reply(item:Fields,anchor:HTMLElement):void {
    const caption=local('回复此批注','Reply to this annotation');
    const dialog=element('dialog','pdf-scan-preview pdf-review-reply');
    dialog.setAttribute('aria-label',caption);
    const heading=element('header');
    const key=stringValue(item.id);
    const drafts=display.replyDrafts??=new Map<string,{author:string;text:string}>();
    const previous=drafts.get(key);
    const cancel=button(local('取消','Cancel'),()=>{drafts.delete(key);dialog.close()},'x');
    heading.append(element('strong','',caption),cancel);
    const form=element('form','pdf-review-reply-form');
    const author=input(local('作者','Author'),'mokrew'), contents=element('textarea');
    contents.setAttribute('aria-label',local('回复内容','Reply'));
    contents.rows=4;
    if(previous){contents.value=previous.text;author.value=previous.author}
    const remember=()=>{
      if(contents.value.trim())drafts.set(key,{text:contents.value,author:author.value});
      else drafts.delete(key);
    };
    contents.addEventListener('input',remember);
    author.addEventListener('input',remember);
    contents.required=true;
    const status=element('div','muted');
    status.setAttribute('role','status');
    const send=button(local('提交回复','Post reply'),()=>form.requestSubmit(),undefined,'primary-button');
    form.append(element('p','muted',stringValue(item.contents)),field(local('作者','Author'),author),
      field(local('回复内容','Reply'),contents),status,
      button(local('保留草稿并返回','Keep draft and return'),()=>{remember();dialog.close()}),send);
    dialog.append(heading,form);
    // The second press of a double click on Reply can land on the modal
    // backdrop after the first press has already focused the draft.
    dialog.addEventListener('mousedown',event=>{
      if (event.target!==dialog || event.button!==0) return;
      const bounds=dialog.getBoundingClientRect();
      if (event.clientX<bounds.left || event.clientX>=bounds.right
        || event.clientY<bounds.top || event.clientY>=bounds.bottom) event.preventDefault();
    });
    const detach=new MutationObserver(()=>{if (!panel.isConnected && dialog.open) dialog.close()});
    dialog.addEventListener('close',()=>{
      delete panel.dataset.pdfReviewReply;
      detach.disconnect();
      dialog.remove();
      if (anchor.isConnected && document.activeElement===document.body) anchor.focus({preventScroll:true});
    },{once:true});
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if (!contents.value.trim() || send.disabled) return;
      send.disabled=cancel.disabled=true;
      app.act(async()=>{
        try { await batch?.apply([replyAt(item,{authorName:author.value.trim(),text:contents.value})]);drafts.delete(key);dialog.close() }
        catch (error) {
          status.textContent=error instanceof Error ? error.message : String(error);
          send.disabled=cancel.disabled=false;
        }
      });
    });
    dialog.addEventListener('cancel',event=>{if(send.disabled)event.preventDefault();else drafts.delete(key)});
    document.body.append(dialog);
    detach.observe(target.ownerDocument.body,{childList:true,subtree:true});
    dialog.showModal();
    if (batch) panel.dataset.pdfReviewReply=batch.revisionKey;
    contents.focus();
  }
  const clear=button(local('清除批注多选','Clear annotation selection'),()=>{
    batch?.selection.clear();
    syncBatch();
  },'x');
  const remove=button(local('删除选中批注','Delete selected annotations'),event=>{
    const items=batchItems();
    const pages=[...new Set(items.map(item=>numeric(item.pageNumber)))].join(', ');
    const scope=local('仅删除列表中已选的 '+items.length+' 条，涉及第 '+pages+' 页','Delete only '+items.length+' selected rows on pages '+pages);
    panel.dataset.pdfReviewMenuOpen='';
    if(!(event.currentTarget instanceof HTMLElement))return;
    app.popups.menu(event.currentTarget,[{
      label:local('删除 '+items.length+' 条批注','Delete '+items.length+' annotations'),icon:'trash-2',
      run:()=>app.act(()=>batch?.apply(items.map(item=>forItem(item,'deleteAnnotation')))),
    }],{caption:scope,onClose:()=>delete panel.dataset.pdfReviewMenuOpen});
  },'trash-2');
  const hide=button(local('隐藏选中批注','Hide selected annotations'),()=>app.act(()=>batch?.apply(batchItems().map(item=>
    forItem(item,'setAnnotationFlags',{flags:numeric(item.flags)|32})))),'eye-off');
  hide.dataset.hint=local('写入隐藏属性，保存后对所选批注生效','Write the hidden flag to selected annotations on save');
  hide.setAttribute('aria-description',hide.dataset.hint);
  const applyStyle=button(local('设置选中批注颜色','Set selected annotation color'),event=>{
    const items=batchItems();
    const colors=colorValues(items);
    const initial=colors.size===1 ? colors.values().next().value : undefined;
    if(!(event.currentTarget instanceof HTMLElement))return;
    app.form(event.currentTarget,[{id:'color',label:local('颜色','Color'),type:'color',value:initial ?? '#cf4129'}],values=>{
      const color=(values.color?.match(/[a-f\d]{2}/giu) ?? []).map(value=>parseInt(value,16)/255);
      const commands=items.flatMap(item=>{
        const operation=pdfAnnotationUpdateOperation(stringValue(item.subtype));
        return operation && item.subtype!=='FileAttachment' ? [forItem(item,operation,{color})] : [];
      });
      return batch?.apply(commands);
    });
  },'palette');
  if (batch) {
    const note=element('span','pdf-hide-note',local('隐藏选中批注会写入文件，保存后仍隐藏。','Selected annotations stay hidden after saving.'));
    batchBar.append(batchStatus,applyStyle,hide,remove,clear,note);
    panel.append(batchBar);
  }
  function syncBatch():void {
    const items=batchItems();
    const styled=appearanceItems(items);
    const opacity=new Set(styled.map(item=>typeof item.opacity==='number' ? item.opacity : 1));
    const total=batch?.selection.size??0;
    batchBar.hidden=total===0;
    hide.disabled=remove.disabled=items.length===0;
    batchStatus.textContent=[items.length+local(' 条可编辑批注',' editable annotations'),
      local('显示 '+rendered.size+' 条，已选 '+total+' 条','Showing '+rendered.size+' · selected '+total),
      total>items.length?local('不处理被筛除或折叠的 '+(total-items.length)+' 条','Excluded by filters or collapsed groups '+(total-items.length)):'',
      colorValues(items).size>1 ? local('颜色混合','Mixed colors') : '',
      opacity.size>1 ? local('不透明度混合','Mixed opacity') : ''].filter(Boolean).join(' · ');
    for (const row of list.querySelectorAll<HTMLElement>('[data-pdf-review-annotation][aria-pressed]')) {
      row.setAttribute('aria-pressed',String(Boolean(batch?.selection.has(row.dataset.pdfReviewAnnotation??''))));
    }
    applyStyle.disabled=!styled.length;
    batch?.changed();
  }
  const replies = new Map<string, Fields[]>();
  const rendered = new Set<string>();
  function render(item: Fields, depth: number) {
    const id = stringValue(item.id);
    if (rendered.has(id)) return;
    rendered.add(id);
    const entry = element('div', 'pdf-review-entry');
    entry.style.paddingInlineStart = Math.min(depth, 5) * 10 + 'px';
    const thread = replies.get(stringValue(item.ref)) ?? [];
    if (thread.length) {
      const open = expanded.has(id);
      const toggle = button(local(open ? '收起回复' : '展开回复', open ? 'Collapse replies' : 'Expand replies'),
        event => {
          if(event.currentTarget instanceof HTMLElement)event.currentTarget.blur();
          if (open) expanded.delete(id);
          else expanded.add(id);
          refresh();
        }, open ? 'chevron-down' : 'chevron-right', 'pdf-review-thread');
      toggle.dataset.pdfReviewThread = id;
      toggle.setAttribute('aria-expanded', String(open));
      entry.append(toggle);
    }
    const contents = stringValue(item.contents);
    const replaced=item.intent==='Replace' && item.subtype==='Caret'
      ? index.find(child=>child.intent==='StrikeOutTextEdit' && child.inReplyToRef===item.ref && child.replyType==='Group') : undefined;
    const quote=replaced ? visibility.excerpt?.(replaced) :
      ['Highlight','StrikeOut','Underline','Squiggly'].includes(stringValue(item.subtype)) ? visibility.excerpt?.(item) : undefined;
    const heading = replaced ? (quote || local('建议替换','Replace'))+' → '+contents : contents || quote || stringValue(item.subtype);
    const selectable=Boolean(batch && pdfEditableAnnotation(item) && !['Link','Popup','Redact','Widget'].includes(stringValue(item.subtype)));
    const row = button(heading, event => {
      if(event.currentTarget instanceof HTMLElement)event.currentTarget.blur();
      if (batch) {
        if ((event.metaKey || event.ctrlKey) && selectable) {
          if (batch.selection.has(id)) batch.selection.delete(id);
          else batch.selection.add(id);
        } else if (!event.metaKey && !event.ctrlKey) batch.selection.clear();
        syncBatch();
      }
      show(item);
    }, undefined, 'pdf-review-row');
    row.dataset.pdfReviewAnnotation = id;
    if (selectable) row.setAttribute('aria-pressed',String(Boolean(batch?.selection.has(id))));
    if (id === selected) row.setAttribute('aria-current', 'true');
    const sender = stringValue(item.title);
    const page = local('第 ', 'Page ') + numeric(item.pageNumber) + (app.language.startsWith('zh') ? ' 页' : '');
    const state = states.get(stringValue(item.ref));
    const time=reviewTime(item);
    const parsed=object(item.reviewDate);
    const date=Number.isFinite(time)
      ? new Intl.DateTimeFormat(app.language,{dateStyle:'medium',timeStyle:'long'}).format(time)
      : parsed.state==='valid' ? [parsed.display,parsed.zone].filter(Boolean).join(' ')
      : parsed.state==='invalid' ? local('日期无效','Invalid date') : local('未提供时间','Time not provided');
    const details = element('span', 'muted',
      [sender,page,date,state==='Completed' ? local('已解决','Resolved') : state==='None' ? local('已重新打开','Reopened') : '']
        .filter(Boolean).join(' · '));
    const language = stringValue(item.language);
    if (contents && language) {
      row.lang = language;
      details.lang = app.language;
    }
    const description=element('span','pdf-review-description');
    description.append(icon(annotationIcons[stringValue(item.subtype)] || 'message-square'),element('span','',heading));
    row.replaceChildren(description,details);
    if(quote) {
      row.dataset.excerpt=quote;
      if(contents && !replaced)row.insertBefore(element('span','pdf-review-quote',quote),details);
    }
    const color=pdfAnnotationColor(item.color);
    if(color) {
      const swatch=element('span','pdf-review-swatch');
      swatch.style.backgroundColor=color;
      swatch.title=color;
      description.prepend(swatch);
    }
    if (item.inReplyToRef) row.dataset.reply = '';
    const more=button(local('批注更多操作','More annotation actions'),event=>{
      const anchor=event.currentTarget;
      if(!(anchor instanceof HTMLElement))return;
      const editable=selectable && isList(item.rect) && item.rect.length===4;
      const completed=state==='Completed';
      panel.dataset.pdfReviewMenuOpen='';
      app.popups.menu(anchor,[{
        label:local('定位此批注','Locate this annotation'),icon:'locate',run:()=>show(item),
      },...(editable && id===selected ? [{label:local('回复此批注','Reply to this annotation'),icon:'message-square',run:()=>reply(item,anchor)},
        {label:completed ? local('重新打开此批注','Reopen this annotation') : local('解决此批注','Resolve this annotation'),
          icon:completed?'rotate-ccw':'check',run:()=>app.act(()=>batch?.apply([replyAt(item,{authorName:'mokrew',text:'',
            stateModel:'Review',state:completed?'None':'Completed'})]))}] : []),{
        label:local('展开此批注的回复','Show replies to this annotation'),icon:'messages-square',disabled:!thread.length,
        run:()=>{expanded.add(id);drawRows()},
      }],{onClose:()=>delete panel.dataset.pdfReviewMenuOpen});
    },'ellipsis','pdf-review-more');
    more.setAttribute('aria-haspopup','menu');
    more.dataset.pdfReviewMore=id;
    entry.append(row,more);
    list.append(entry);
    if(id===selected && selectable && isList(item.rect) && item.rect.length===4) {
      const respond=button(local('回复此批注','Reply to this annotation'),()=>reply(item,respond),undefined,'pdf-card-reply');
      list.append(respond);
    }
    if (expanded.has(id)) for (const child of thread) render(child, depth + 1);
  }
  function drawRows():void {
    visible=pdfReviewAnnotations(index,author,display);
    replies.clear();
    rendered.clear();
    list.replaceChildren();
    const byRef=new Set(visible.map(item=>stringValue(item.ref)).filter(Boolean));
    for (const item of visible) {
      const parent=stringValue(item.inReplyToRef);
      if (!parent || !byRef.has(parent)) continue;
      const thread=replies.get(parent) ?? [];
      thread.push(item);
      replies.set(parent,thread);
    }
    const collapsed=display.collapsed ??= new Set<number>();
    if(display.order==='page') {
      const groups=new Map<number,Fields[]>(),totals=new Map<number,number>();
      for(const item of pdfReviewAnnotations(index)) {
        const page=numeric(item.pageNumber);
        totals.set(page,(totals.get(page)??0)+1);
      }
      for(const item of visible) {
        const page=numeric(item.pageNumber);
        const pageRows=groups.get(page)??[];
        pageRows.push(item);groups.set(page,pageRows);
      }
      for(const [page,items] of groups) {
        const group=button(local('第 '+page+' 页','Page '+page)+' · '+items.length+' / '+totals.get(page),()=>{
          if(collapsed.has(page))collapsed.delete(page);
          else collapsed.add(page);
          drawRows();
          list.querySelector<HTMLElement>('[data-review-page="'+page+'"]')?.focus({preventScroll:true});
        },undefined,'pdf-review-page');
        group.dataset.reviewPage=String(page);
        group.setAttribute('aria-expanded',String(!collapsed.has(page)));
        list.append(group);
        if(!collapsed.has(page))for(const item of items) if(!byRef.has(stringValue(item.inReplyToRef)))render(item,0);
      }
    } else for (const item of visible) if (!byRef.has(stringValue(item.inReplyToRef))) render(item,0);
    if (!list.childElementCount) for (const item of visible) render(item,0);
    const filtered=Boolean(author || display.query.trim());
    const hiddenSelection=!!selected && !rendered.has(selected) && index.some(item=>item.id===selected);
    excluded.hidden=!hiddenSelection;
    excluded.textContent=hiddenSelection?local('当前批注未在列表中显示，可清除筛选并展开所在页。','Clear filters to show the selected comment and expand its page.'):'';
    clearFilters.hidden=!filtered && !hiddenSelection;
    if (!list.childElementCount) list.append(element('div','muted pdf-review-empty',
      filtered ? local('没有符合条件的批注','No matching annotations') : local('当前文档没有可显示的批注','No visible comments in this document')));
    if (batch) syncBatch();
    const active=list.querySelector<HTMLElement>('[aria-current="true"]');
    if (active && list.clientHeight) {
      const row=active.getBoundingClientRect(),pane=list.getBoundingClientRect();
      list.scrollTop+=Math.max(row.bottom-pane.bottom,0)+Math.min(row.top-pane.top,0);
    }
  }
  order.addEventListener('change',()=>{if(order.value==='page'||order.value==='time'||order.value==='author')display.order=order.value;drawRows()});
  query.addEventListener('input',()=>{display.query=query.value;drawRows()});
  panel.append(list);
  const current = index.find(item => item.id === selected);
  const scale=object(current?.measurementScale);
  const measurement=object(current?.measurement);
  const ratio=stringValue(scale.ratio);
  const amount=stringValue(measurement.formatted) || (typeof measurement.value==='number'
    ? [Number(measurement.value.toPrecision(8)),stringValue(measurement.unit)].join(' ') : '');
  if (ratio) panel.append(element('p','muted',local('比例','Scale')+' · '+ratio));
  if (amount) panel.append(element('p','muted',local('测量值','Measurement')+' · '+amount));
  const attachment = object(current?.fileAttachment);
  if (typeof attachment.resourceId === 'string' && typeof attachment.filename === 'string') {
    const asset = attachment.resourceId;
    const name = attachment.filename.split(/[\\/]/u).at(-1) || attachment.filename;
    panel.append(button(local('下载 ', 'Download ') + name, () => app.act(() => download(asset, name)), 'download', 'pdf-review-download'));
  }
  target.append(panel);
  drawRows();
}
