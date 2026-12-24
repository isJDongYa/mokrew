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
import type { wordLiveSpelling } from './word-proofing.js';
import { element, button } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const positions=new Intl.Segmenter(undefined,{granularity:'grapheme'});
const count=(text:string)=>Array.from(positions.segment(text)).length;

// Overtype changes the replacement range of a direct text input. The normal
// AST command still validates permissions, formats, revisions and history.
export function wordOvertypeEnd(text:string,start:number,insert:string) {
  if (!insert || start>=text.length || /[\r\n\t]/u.test(insert)) return start;
  let end=start,remaining=count(insert);
  for(const {segment} of positions.segment(text.slice(start))) {
    if (/[\r\n\t\ufffc]/u.test(segment)) break;
    end+=segment.length;
    if (--remaining===0) break;
  }
  return end;
}

type WordStatusSource={
  page?:HTMLElement;sections:string[];section?:string;track:boolean;enabled:boolean;
};
type LinePosition={top:number;line:number;column:number};
function caretPosition(page:HTMLElement):LinePosition|undefined {
  const selection=page.ownerDocument.getSelection(),point=selection?.focusNode;
  const focus=point instanceof Element?point:point?.parentElement;
  const paragraph=focus?.closest<HTMLElement>('[data-paragraph]');
  if (!point || !selection || !paragraph || !page.contains(paragraph)) return;
  const range=new Range();
  range.setStart(point,selection.focusOffset);range.collapse(true);
  let cursor=range.getBoundingClientRect();
  if (!cursor.height) {
    // A tab occupies horizontal space only. Its zero-height box sits on
    // the baseline, so borrow the surrounding line's vertical bounds.
    range.selectNodeContents(paragraph);
    const box=Array.from(range.getClientRects()).find(r=>r.height>0&&r.top<=cursor.top&&r.bottom>=cursor.top);
    if (!box) return;
    cursor=box;
  }
  const sheet=page.getBoundingClientRect();
  const scale=sheet.width/page.offsetWidth;
  if (!scale) return;
  const centre=cursor.top+cursor.height/2;
  // One line can contain several typefaces, nested spans and direction
  // changes. Count intersecting glyph boxes once, on the active page only.
  const rects:DOMRect[]=[];
  for (const block of page.querySelectorAll<HTMLElement>('[data-paragraph]')) {
    if (block!==paragraph && block.closest('header,footer,[data-word-story]'))continue;
    if (block.getBoundingClientRect().top>centre) continue;
    // Paragraph borders and layout guides have boxes of their own. Only
    // include text fragments, and count a genuinely empty line once.
    const leaves=document.createTreeWalker(block,NodeFilter.SHOW_TEXT);
    const before=rects.length;
    while(leaves.nextNode()){
      if(leaves.currentNode.parentElement?.closest('[aria-hidden=true],[data-word-decoration]'))continue;
      range.selectNodeContents(leaves.currentNode);
      for(const r of range.getClientRects())if(r.height>0&&r.width>0)rects.push(r);
    }
    if(rects.length===before)rects.push(block.getBoundingClientRect());
  }
  let last=-Infinity,line=1;
  for (const box of rects.sort((a,b)=>a.top-b.top)) {
    if (box.bottom>centre || box.top+box.height/2<=last) continue;
    last=box.bottom;
    line++;
  }
  // The reported column is a logical grapheme index from this visual line,
  // not a pixel offset. Find the leading text node with a binary search for
  // the first character after a soft wrap.
  let column=1;
  const walker=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
  const prefix=new Range();prefix.setStart(paragraph,0);prefix.setEnd(point,selection.focusOffset);
  while(walker.nextNode()){
    const node=walker.currentNode;
    if(!(node instanceof Text))continue;
    if (!prefix.intersectsNode(node)) continue;
    if(node.parentElement?.closest('[aria-hidden=true],[data-word-decoration]'))continue;
    const length=node===point?selection.focusOffset:node.length;
    if(!length)continue;
    range.setStart(node,0);range.setEnd(node,length);
    const boxes=Array.from(range.getClientRects());
    if(node.parentElement?.closest('[data-word-tab]')) {
      if(boxes.some(r=>r.top>=cursor.top&&r.top<=cursor.bottom))column+=length;
      continue;
    }
    if (!boxes.some(rect=>rect.top<=centre&&rect.bottom>=centre)) continue;
    let first=0,last=length;
    while(first<last) {
      const middle=first+Math.floor((last-first)/2);
      range.setStart(node,middle);range.setEnd(node,middle+1);
      if(range.getBoundingClientRect().bottom<centre)first=middle+1;
      else last=middle;
    }
    column+=count(node.data.slice(first,length));
  }
  return {top:(cursor.top-sheet.top)/scale*2.54/96,line,column};
}

export function installWordStatusMenu(app:Workbench,bar:HTMLElement,page:HTMLElement,words:HTMLElement,
  state:()=>WordStatusSource,go:(anchor:HTMLElement)=>void,stats:(anchor:HTMLElement)=>void,restore:()=>()=>void,
  spelling:ReturnType<typeof wordLiveSpelling>) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const key=app.storage(':word-status-hidden');
  const fields=[
    ['number',['页码','Page number']],['page',['页面','Page']],['section',['节','Section']],
    ['position',['垂直页位置','Vertical page position']],['line',['行号','Line']],['column',['列','Column']],
    ['count',['字数统计','Word count']],['unit',['单位','Unit']],['replace',['改写','Overtype']],['track',['修订','Track changes']],
    ['spell',['拼写检查','Spelling']],['tone',['护眼模式','Paper tint']],['views',['视图快捷方式','View shortcuts']],
    ['zoom',['显示比例','Zoom']],['slider',['缩放滑块','Zoom slider']],['full',['全屏显示','Full screen']],
  ] as const;
  type Kind=typeof fields[number][0];
  const defaults='number section position line column unit replace track';
  const hidden=new Set((localStorage.getItem(key)??defaults).split(' ').filter(Boolean));
  const nodes=new Map<Kind,HTMLElement>([['page',page],['count',words]]);
  let overtype=false;
  const toggle=button(label(['切换输入时拼写检查','Toggle spelling while typing']),spelling.toggle);
  const arrow=button(label(['拼写检查菜单','Spelling menu']),()=>spelling.menu(arrow,restore()),'chevron-down');
  for(const target of [toggle,arrow]){
    target.disabled=!spelling.available;
    target.onmousedown=e=>{if(e.button===0)e.preventDefault()};
  }
  arrow.setAttribute('aria-haspopup','menu');
  function action(node:HTMLElement,run:()=>void) {
    node.setAttribute('role','button');node.tabIndex=0;
    node.addEventListener('mousedown',e=>{if(e.button===0)e.preventDefault()});
    node.addEventListener('click',()=>{if(state().enabled)run()});
    node.addEventListener('keydown',event=>{
      if (event.key==='Enter'||event.key===' ') {event.preventDefault();node.click()}
    });
  }
  for (const [name,caption] of fields) {
    if(['tone','views','zoom','slider','full'].includes(name))continue;
    let item=nodes.get(name);
    if (!item) {
      item=element('span','word-status-item');
      item.hidden=true;
      if(name==='number') page.before(item);
      else if(name==='section'||name==='line'||name==='column'||name==='position')words.before(item);
      else if(words.parentElement)words.parentElement.insertBefore(item,words.parentElement.querySelector('.word-collected-status'));
      nodes.set(name,item);
    }
    item.dataset.wordStatus=name;
    item.dataset.hint=label(caption);
    if(name==='page'||name==='number'||name==='section')action(item,()=>go(item));
    if(name==='count')action(item,()=>stats(item));
    if(name==='spell')item.append(toggle,arrow);
    if(name==='replace')action(item,()=>{
      overtype=!overtype;item.setAttribute('aria-pressed',String(overtype));refresh();
    });
  }
  function values(force:boolean) {
    const data=state();
    const target=data.page;
    const section=data.sections.indexOf(data.section??'')+1;
    const measured=target&&(force||['position','line','column'].some(n=>!hidden.has(n)))?caretPosition(target):undefined;
    const cm=label(['厘米','cm']);
    const on=(v:boolean)=>label(v?['开启','On']:['关闭','Off']);
    return {
      number:target?.dataset.pageLabel||target?.dataset.documentPage||'—',
      page:page.textContent??'',section:section?section+'/'+data.sections.length:'—',
      position:measured?Number(measured.top.toFixed(2))+' '+cm:'—',
      line:String(measured?.line??'—'),column:String(measured?.column??'—'),unit:cm,
      count:words.textContent??'',replace:on(overtype),track:on(data.track),
      spell:on(spelling.settings().enabled),
      tone:on(bar.querySelector('[data-word-view="tone"]')?.getAttribute('aria-pressed')==='true'),views:'',full:'',
      zoom:bar.querySelector<HTMLInputElement>('.word-status-tools input[data-zoom]')?.value??'',slider:'',
    };
  }
  function refresh(){
    bar.dataset.wordHidden=Array.from(hidden).join(' ');
    const active=state().enabled;
    let row:ReturnType<typeof values>|undefined;
    for(const [name,node] of nodes) {
      if(name==='page'||name==='count')continue;
      node.hidden=!active||hidden.has(name);
      if(node.hidden)continue;
      row??=values(false);
      if(name==='spell'){
        const on=spelling.settings().enabled;
        toggle.textContent=label(on?['拼写检查 · 打开','Spelling · On']:['拼写检查 · 关闭','Spelling · Off']);
        toggle.setAttribute('aria-pressed',String(on));
        continue;
      }
      const content=name==='position'||name==='unit'?row[name]:node.dataset.hint+' '+row[name];
      if(node.textContent!==content)node.textContent=content;
    }
  }
  refresh();
  bar.addEventListener('mousedown',event=>{
    if(event.button===2 && state().enabled && !(event.target instanceof Element && event.target.closest('.editor-tools')))
      event.preventDefault();
  });
  bar.addEventListener('contextmenu',event=>{
    if(!state().enabled || !(event.target instanceof Element) || event.target.closest('.editor-tools'))return;
    event.preventDefault();
    const summary=values(true),back=restore();
    const items=fields.map(([name,caption])=>({
      label:label(caption),checkbox:true,checked:!hidden.has(name),separated:['line','count','unit','replace','tone','full'].includes(name),
      shortcut:summary[name],
      run(){
        if(hidden.has(name))hidden.delete(name);else hidden.add(name);
        back();refresh();localStorage.setItem(key,bar.dataset.wordHidden ?? '');
      }}));
    app.popups.menu({x:event.clientX,y:event.clientY,width:0,height:0},items,{
      caption:label(['自定义状态栏','Customize status bar']),word:true,preserveFocus:true,
    });
  });
  return {refresh,overtype:()=>overtype};
}

type StatusLayout='pages'|'outline'|'web';
type StatusActions={
  layout:(mode:StatusLayout)=>void;writing:()=>void;full:()=>void;tone:()=>void;
  read:()=>{mode:StatusLayout;warm:boolean;focus:boolean;fullscreen:boolean;inStory:boolean};
};
export function wordViewShortcuts(app:Workbench,ops:StatusActions) {
  const command=(name:Caption,glyph:string,key:string,run:()=>void)=>{
    const item=button(officeLabel(app,name),()=>{
      app.popups.closeAll();run();
    },glyph);
    item.dataset.wordView=key;
    item.onmousedown=event=>{if(event.button===0)event.preventDefault()};
    return item;
  };
  const tone=command(['护眼模式','Paper tint'],'eye','tone',ops.tone);
  const full=command(['全屏显示','Full screen'],'maximize','full',ops.full);
  const paper=command(['页面视图','Print layout'],'file','pages',()=>ops.layout('pages'));
  const outline=command(['大纲视图','Outline view'],'list-tree','outline',()=>ops.layout('outline'));
  const web=command(['网页布局','Web layout'],'globe','web',()=>ops.layout('web'));
  const writing=command(['写作模式','Focus mode'],'pen-line','writing',ops.writing);
  const group=element('div','word-status-layout');
  group.setAttribute('role','group');
  group.setAttribute('aria-label',officeLabel(app,['视图快捷方式','View shortcuts']));
  group.append(paper,outline,web,writing);
  const sync=()=>{
    const {mode,warm,focus,fullscreen,inStory}=ops.read();
    for(const item of [paper,outline,web]){
      item.setAttribute('aria-pressed',String(item.dataset.wordView===mode));
      item.disabled=inStory;
    }
    writing.disabled=inStory||mode==='outline';
    writing.setAttribute('aria-pressed',String(focus));
    tone.setAttribute('aria-pressed',String(warm));
    full.setAttribute('aria-pressed',String(fullscreen));
  };
  return {sync,mount(bar:HTMLElement){bar.prepend(tone,group);bar.append(full);sync()}};
}
