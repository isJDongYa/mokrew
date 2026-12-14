import { button, element, field, icon, input } from './dom.js';
import { numeric, object, officeLabel, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { pdfAnnotationColor, pdfAnnotationUpdateOperation, pdfEditableAnnotation } from './office-pdf-annotations.js';

export type PdfReviewDisplay={query:string;order:'page'|'time'|'author'};
export function pdfReviewStates(index:Fields[]) {
  return new Map(index.flatMap(item=>item.stateModel==='Review' && typeof item.inReplyToRef==='string'
    ? [[item.inReplyToRef,stringValue(item.state)] as const] : []));
}
const annotationIcons:Record<string,string>={Text:'sticky-note',FreeText:'text-cursor-input',Highlight:'highlighter',
  Underline:'underline',Squiggly:'waves',StrikeOut:'strikethrough',FileAttachment:'paperclip',Stamp:'stamp',
  Square:'square',Circle:'circle',Line:'slash',Ink:'pen-tool'};
function reviewTime(item:Fields):number {
  const raw=stringValue(item.modifiedAt ?? item.createdAt);
  const parts=/^D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?(Z|[+-]\d{2}(?:'?\d{2})?'?)?$/u.exec(raw);
  if (!parts) return Date.parse(raw);
  const [,year,month='01',day='01',hour='00',minute='00',second='00',zone='Z']=parts;
  const offset=zone.replaceAll("'",'').replace(/^([+-]\d{2})(\d{2})?$/u,(_,hours,minutes)=>hours+':'+(minutes ?? '00'));
  return Date.parse(`${year}-${month}-${day}T${hour}:${minute}:${second}${offset}`);
}
export function pdfReviewAnnotations(index: Fields[], author='',display?:PdfReviewDisplay): Fields[] {
  const query=display?.query.trim().normalize('NFKC').toLocaleLowerCase();
  const rows=index.filter(item=>item.screenVisible!==false && !(numeric(item.flags)&(2|32)) && !item.stateModel
    && (!author || stringValue(item.title)===author) && (!query || [item.title,item.contents,item.subtype].some(value=>
      stringValue(value).normalize('NFKC').toLocaleLowerCase().includes(query))));
  const page=(left:Fields,right:Fields)=>numeric(left.pageNumber)-numeric(right.pageNumber);
  if (display?.order==='time') return rows.sort((left,right)=>(reviewTime(right)||-Infinity)-(reviewTime(left)||-Infinity) || page(left,right));
  if (display?.order==='author') return rows.sort((left,right)=>stringValue(left.title).localeCompare(stringValue(right.title)) || page(left,right));
  return rows.sort(page);
}

export function mountPdfReview(app: Workbench, target: HTMLElement, index: Fields[], selected: string, author: string,
  filter: (author: string) => void, show: (annotation: Fields) => void, download: (id: string, name: string) => Promise<void>,
  expanded: Set<string>, refresh: () => void, display:PdfReviewDisplay, visibility:{hidden:boolean;toggle:()=>Promise<void>}, batch?: {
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
  select.addEventListener('change', () => { select.blur(); filter(select.value) });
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
  filters.append(visibilityButton);
  panel.append(filters);
  const states=pdfReviewStates(index);
  const list = element('div', 'pdf-review-items');
  let visible:Fields[]=[];
  const batchItems=()=>visible.filter(item=>batch?.selection.has(stringValue(item.id)) && pdfEditableAnnotation(item)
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
    const box=item.rect as number[];
    return {operation:'addReplyAnnotation',pageNumber:item.pageNumber,parentAnnotationId:item.id,
      replyType:'R',x:box[2]!+4,y:box[1]!,width:22,height:22,...values};
  };
  function reply(item:Fields,anchor:HTMLElement):void {
    const caption=local('回复此批注','Reply to this annotation');
    const dialog=element('dialog','pdf-scan-preview pdf-review-reply');
    dialog.setAttribute('aria-label',caption);
    const heading=element('header');
    const cancel=button(local('取消','Cancel'),()=>dialog.close(),'x');
    heading.append(element('strong','',caption),cancel);
    const form=element('form','pdf-review-reply-form');
    const author=input(local('作者','Author'),'mokrew'), contents=element('textarea');
    contents.setAttribute('aria-label',local('回复内容','Reply'));
    contents.rows=4;
    contents.required=true;
    const status=element('div','muted');
    status.setAttribute('role','status');
    const send=button(local('提交回复','Post reply'),()=>form.requestSubmit(),undefined,'primary-button');
    form.append(element('p','muted',stringValue(item.contents)),field(local('作者','Author'),author),
      field(local('回复内容','Reply'),contents),status,send);
    dialog.append(heading,form);
    const detach=new MutationObserver(()=>{if (!panel.isConnected && dialog.open) dialog.close()});
    dialog.addEventListener('close',()=>{
      detach.disconnect();
      dialog.remove();
      if (anchor.isConnected) anchor.focus({preventScroll:true});
    },{once:true});
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if (!contents.value.trim() || send.disabled) return;
      send.disabled=cancel.disabled=true;
      app.act(async()=>{
        try { await batch?.apply([replyAt(item,{authorName:author.value.trim(),text:contents.value})]);dialog.close() }
        catch (error) {
          status.textContent=error instanceof Error ? error.message : String(error);
          send.disabled=cancel.disabled=false;
        }
      });
    });
    dialog.addEventListener('cancel',event=>{if(send.disabled)event.preventDefault()});
    document.body.append(dialog);
    detach.observe(target.ownerDocument.body,{childList:true,subtree:true});
    dialog.showModal();
    contents.focus();
  }
  const clear=button(local('清除批注多选','Clear annotation selection'),()=>{
    batch?.selection.clear();
    syncBatch();
  },'x');
  const remove=button(local('删除选中批注','Delete selected annotations'),event=>{
    const items=batchItems();
    app.popups.menu(event.currentTarget as HTMLElement,[{
      label:local('删除 '+items.length+' 条批注','Delete '+items.length+' annotations'),icon:'trash-2',
      run:()=>app.act(()=>batch?.apply(items.map(item=>forItem(item,'deleteAnnotation')))),
    }]);
  },'trash-2');
  const hide=button(local('隐藏选中批注','Hide selected annotations'),()=>app.act(()=>batch?.apply(batchItems().map(item=>
    forItem(item,'setAnnotationFlags',{flags:numeric(item.flags)|32})))),'eye-off');
  const applyStyle=button(local('设置选中批注颜色','Set selected annotation color'),event=>{
    const items=batchItems();
    const colors=colorValues(items);
    const initial=colors.size===1 ? colors.values().next().value : undefined;
    app.form(event.currentTarget as HTMLElement,[{id:'color',label:local('颜色','Color'),type:'color',value:initial ?? '#cf4129'}],values=>{
      const color=(values.color?.match(/[a-f\d]{2}/giu) ?? []).map(value=>parseInt(value,16)/255);
      const commands=items.flatMap(item=>{
        const operation=pdfAnnotationUpdateOperation(stringValue(item.subtype));
        return operation && item.subtype!=='FileAttachment' ? [forItem(item,operation,{color})] : [];
      });
      return batch?.apply(commands);
    });
  },'palette');
  if (batch) {
    batchBar.append(batchStatus,applyStyle,hide,remove,clear);
    panel.append(batchBar);
  }
  function syncBatch():void {
    const items=batchItems();
    const styled=appearanceItems(items);
    const opacity=new Set(styled.map(item=>typeof item.opacity==='number' ? item.opacity : 1));
    batchBar.hidden=items.length===0;
    batchStatus.textContent=[items.length+local(' 条可编辑批注',' editable annotations'),
      colorValues(items).size>1 ? local('颜色混合','Mixed colors') : '',
      opacity.size>1 ? local('不透明度混合','Mixed opacity') : ''].filter(Boolean).join(' · ');
    for (const row of list.querySelectorAll<HTMLElement>('[data-pdf-review-annotation][aria-pressed]')) {
      row.setAttribute('aria-pressed',String(Boolean(batch?.selection.has(row.dataset.pdfReviewAnnotation!))));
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
          (event.currentTarget as HTMLElement).blur();
          if (open) expanded.delete(id);
          else expanded.add(id);
          refresh();
        }, open ? 'chevron-down' : 'chevron-right', 'pdf-review-thread');
      toggle.dataset.pdfReviewThread = id;
      toggle.setAttribute('aria-expanded', String(open));
      entry.append(toggle);
    }
    const contents = stringValue(item.contents);
    const heading = contents || stringValue(item.subtype);
    const selectable=Boolean(batch && pdfEditableAnnotation(item) && !['Link','Popup','Redact','Widget'].includes(stringValue(item.subtype)));
    const row = button(heading, event => {
      (event.currentTarget as HTMLElement).blur();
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
    const date=Number.isFinite(time) ? new Intl.DateTimeFormat(app.language,{dateStyle:'short',timeStyle:'short'}).format(time) : '';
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
    if (item.inReplyToRef) row.dataset.reply = '';
    const more=button(local('批注更多操作','More annotation actions'),event=>{
      const anchor=event.currentTarget as HTMLElement;
      const editable=selectable && Array.isArray(item.rect) && item.rect.length===4;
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
    for (const item of visible) if (!byRef.has(stringValue(item.inReplyToRef))) render(item,0);
    if (!list.childElementCount) for (const item of visible) render(item,0);
    if (!list.childElementCount) list.append(element('div','muted',local('没有符合条件的批注','No matching annotations')));
    if (batch) syncBatch();
    const active=list.querySelector<HTMLElement>('[aria-current="true"]');
    if (active && list.clientHeight) {
      const row=active.getBoundingClientRect(),pane=list.getBoundingClientRect();
      list.scrollTop+=Math.max(row.bottom-pane.bottom,0)+Math.min(row.top-pane.top,0);
    }
  }
  order.addEventListener('change',()=>{display.order=order.value as PdfReviewDisplay['order'];drawRows()});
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
