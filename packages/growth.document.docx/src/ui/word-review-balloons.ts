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
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const views = [
  ['content',['在批注框中显示修订内容','Show revisions in balloons']],
  ['inline',['以嵌入方式显示所有修订','Show all revisions inline']],
  ['authors',['在批注框中显示修订者信息','Show reviewer information in balloons']],
  ['format',['仅在批注框中显示批注与格式设置','Show only comments and formatting in balloons']],
] as const;
const details = [
  ['name',['显示审阅者','Show reviewer']], ['avatar',['显示审阅者头像','Show reviewer avatar']],
  ['date',['显示日期','Show date']], ['time',['显示时间','Show time']],
  ['shade',['显示批注底纹','Shade comments']],
] as const;
type Anchor = {comment:Fields; marker:HTMLButtonElement; range:()=>Range|undefined};
type Row = {card:HTMLButtonElement; anchor:(marks:Map<string,Element>)=>DOMRect|undefined; line:SVGPathElement};

export function wordReviewBalloons(app:Workbench,doc:HTMLElement,kindName:(kind:string)=>string,
  color:(author:string)=>string,refresh:()=>void) {
  const label=(value:Caption)=>officeLabel(app,value);
  let view:typeof views[number][0]='inline';
  const enabled=new Set(details.map(([id])=>id));
  function menu():MenuAction {
    return {label:label(['使用批注框','Balloons']),hoverOpen:true,run:()=>{},children:[
      ...views.map(([id,title])=>({label:label(title),checked:view===id,checkedRole:'menuitemradio' as const,run:()=>{
        view=id;
        refresh();
      }})),
      ...details.map(([id,title],i)=>({label:label(title),separated:!i,checkbox:true,checked:enabled.has(id),run:()=>{
        if(enabled.has(id))enabled.delete(id);else enabled.add(id);
        doc.toggleAttribute('data-word-unshaded-comments',!enabled.has('shade'));
        refresh();
      }})),
    ]};
  }
  const lane=element('aside','word-review-balloons');
  lane.setAttribute('aria-label',label(['批注框','Balloons']));
  const list=element('div','word-balloon-list');
  const lines=document.createElementNS('http://www.w3.org/2000/svg','svg');
  lines.setAttribute('aria-hidden','true');
  lane.append(lines,list);
  let rows:Row[]=[];
  let frame=0;
  const schedule=()=>{if(!frame)frame=requestAnimationFrame(layout)};
  const resize=new ResizeObserver(schedule);
  list.addEventListener('scroll',schedule);
  function close(){
    if(!rows.length&&!lane.parentNode)return;
    doc.removeAttribute('data-word-review-balloons');
    doc.removeEventListener('scroll',schedule);
    resize.disconnect();
    cancelAnimationFrame(frame);frame=0;
    lane.remove();list.replaceChildren();lines.replaceChildren();rows=[];
  }

  // Keep the cards outside the editable/printable paper. Follow the mounted
  // fragments, including after zoom, page virtualization and filter changes.
  function layout(){
    frame=0;
    if(!lane.isConnected){close();return}
    const box=lane.getBoundingClientRect(),viewport=doc.getBoundingClientRect();
    const marks=new Map<string,Element>();
    for(const e of doc.querySelectorAll<HTMLElement>('[data-word-revision-visible=true],[data-word-original-visible]')){
      const ids=e.dataset.wordRevision?[e.dataset.wordRevision]:e.dataset.wordOriginalChanges?.split(' ')??[];
      for(const id of ids)if(!marks.has(id))marks.set(id,e);
    }
    const visible=rows.flatMap(row=>{
      const rect=row.anchor(marks);
      const shown=rect&&rect.bottom>=viewport.top&&rect.top<viewport.bottom&&rect.left<=viewport.right&&rect.right>=viewport.left;
      row.card.hidden=!shown;
      if(!shown){row.line.removeAttribute('d');return []}
      return [{...row,x:Math.min(-2,rect.right-box.left),y:Math.min(box.height-1,rect.bottom-box.top),top:0,height:0}];
    }).sort((a,b)=>a.y-b.y);
    let next=4;
    for(const item of visible){
      item.height=item.card.offsetHeight;
      item.top=Math.max(next,item.y-16);
      next=item.top+item.height+5;
    }
    next=box.height-4;
    for(const item of [...visible].reverse()){
      item.top=Math.min(item.top,next-item.height);
      next=item.top-5;
    }
    const shift=Math.max(0,4-(visible[0]?.top??0));
    for(const {card,line,x,y,top,height} of visible){
      card.style.top=top+shift+'px';
      const end=top+shift+Math.min(16,height/2)-list.scrollTop;
      if(end<0||end>box.height){line.removeAttribute('d');continue}
      line.setAttribute('d',['M',x,y,'H',Math.max(x,-36),'L',5,end].join(' '));
    }
  }

  function render(center:HTMLElement,changes:Fields[],comments:Anchor[],jump:(id:string,members:string[])=>void){
    const items=changes.filter(item=>{
      const kind=stringValue(item.type);
      if(view==='format')return kind.endsWith('-format');
      return view!=='content'||!['insert','move-to','paragraph-insert','cell-insert','row-insert'].includes(kind);
    });
    if(!items.length&&!comments.length){close();return}
    const date=enabled.has('date'),time=enabled.has('time');
    const format=new Intl.DateTimeFormat(app.language,{...(date?{dateStyle:'short'}:{}),...(time?{timeStyle:'short'}:{})});
    const next:Row[]=[];
    const add=(entry:Fields,kind:string,anchor:Row['anchor'],activate:()=>void)=>{
      const author=stringValue(entry.author);
      const detail=kind==='comment'||view!=='authors'?stringValue(entry.text):'';
      const name=enabled.has('name')?author||label(['未知作者','Unknown author']):'';
      const heading=kindName(kind);
      const value=stringValue(entry.date),stamp=new Date(value);
      const when=(date||time)&&Number.isFinite(stamp.getTime())?format.format(stamp):'';
      const text=[name,when,heading,detail].filter(Boolean).join(' · ');
      const card=button(text,activate,undefined,'word-balloon');
      card.dataset.wordBalloon=(kind==='comment'?'comment:':'change:')+stringValue(entry.id);
      card.title=text;
      const header=element('span','word-balloon-header');
      const initials=stringValue(entry.initials)||author.split(/\s+/u).slice(0,2).map(part=>Array.from(part)[0]).join('');
      if(enabled.has('avatar')&&initials){
        const avatar=element('span','word-balloon-avatar',Array.from(initials).slice(0,3).join(''));
        avatar.setAttribute('aria-hidden','true');header.append(avatar);
      }
      if(name)header.append(element('strong','',name));
      if(when){
        const timeLabel=element('time','',when);
        timeLabel.dateTime=value;header.append(timeLabel);
      }
      const content=element('span','word-balloon-text',heading+(detail?' · '+detail:''));
      card.replaceChildren(...(header.childElementCount?[header,content]:[content]));
      const ink=color(author);
      card.style.setProperty('--balloon-ink',ink);
      const line=document.createElementNS('http://www.w3.org/2000/svg','path');
      line.dataset.wordBalloonLine=card.dataset.wordBalloon;
      line.setAttribute('stroke',ink);
      next.push({card,line,anchor});
    };
    for(const entry of items){
      const id=stringValue(entry.id);
      add(entry,stringValue(entry.type),marks=>marks.get(id)?.getClientRects()[0],()=>jump(id,[id]));
    }
    for(const {comment,marker,range} of comments){
      add(comment,'comment',()=>marker.isConnected&&!marker.hidden?range()?.getClientRects()[0]??marker.getBoundingClientRect():undefined,()=>marker.click());
    }
    rows=next;
    doc.dataset.wordReviewBalloons=view;
    list.replaceChildren(...rows.map(row=>row.card));
    lines.replaceChildren(...rows.map(row=>row.line));
    if(!lane.isConnected){
      center.after(lane);
      resize.observe(doc);resize.observe(lane);
      doc.addEventListener('scroll',schedule,{passive:true});
    }
    // A scroll can also refresh the ribbon. Position newly created cards
    // before this frame paints so they never overlap at the top of the lane.
    cancelAnimationFrame(frame);
    layout();
  }
  return {menu,render,close,get active(){return view!=='inline'}};
}
