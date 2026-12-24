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
import { type Caption } from '@mokrew/workbench/ui/values';
import { omitUndefined, itemAt, type Fields, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { openWordSettings, opt } from './word-settings.js';
import { wordFragmentStart, wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { visibleLines } from './word/render/word-page-margins.js';

type Point = { id:string; offset:number; page:number; comment?:string };
export type WordLocation = Point & {name:string;comment?:string};
function destinations(word:Fields,pages:HTMLElement[],current:Point) {
  const pagePoints:WordLocation[]=[], bookmarks:WordLocation[]=[], comments:WordLocation[]=[];
  const items:Record<string,WordLocation[]>={page:pagePoints,section:[],bookmark:bookmarks,comment:comments,footnote:[],endnote:[]};
  const positions=new Map<string,WordLocation[]>();
  const position=(id:string,offset:number)=>positions.get(id)?.findLast(point=>point.offset<=offset);
  const paragraphs:HTMLElement[]=[];
  const add=(kind:string,id:string,offset=0,name='',comment?:string)=>{
    const p=position(id,offset);
    if (p) (items[kind] ??= []).push(omitUndefined({...p,offset,name:name||p.name,comment}));
  };
  for(const [i,page] of pages.entries()) {
    const lines=[...page.querySelectorAll<HTMLElement>('p[data-paragraph]')].filter(p=>
      !p.closest('[hidden],.word-page-story,.word-page-notes,[data-word-repeated-header]'));
    // The fragment immediately following a standalone page break is an
    // editable position, but it is not the first text of the next page.
    // Retain it for line navigation and as a fallback on a blank page.
    const landing = lines.find(p=>p.dataset.wordHardBreakOrdinal===undefined ||
      p.textContent || p.querySelector('img,[data-word-graphic],[data-word-equation-ordinal]')) ?? lines[0];
    for (const p of lines) {
      const id=p.dataset.paragraph;
      if (!id) continue;
      const point={id,offset:wordFragmentStart(p),page:i+1,name:p.textContent?.slice(0,42)||String(i+1)};
      const fragments=positions.get(id);
      if(fragments) fragments.push(point); else positions.set(id,[point]);
      if(p===landing) pagePoints.push(point);
      for (const marker of p.querySelectorAll<HTMLElement>('[data-word-note-ref]')) {
        const kind=marker.dataset.wordNoteRef?.split(':')[0];
        if (kind==='footnote'||kind==='endnote') {
          if (!marker.parentNode) continue;
          const index=Array.from(marker.parentNode.childNodes).indexOf(marker);
          add(kind,id,wordSourceOffset(p,{node:marker.parentNode,offset:index}),marker.textContent+' · '+point.name);
        }
      }
      paragraphs.push(p);
    }
  }
  const order=new Map([...positions.keys()].map((id,i)=>[id,i]));
  const firstRendered=(blocks:Fields[]):string|undefined=>{
    for(const block of blocks) {
      const id=stringValue(block.id);
      if (positions.has(id)) return id;
      for(const row of records(block.rows)) for(const cell of records(row.cells)) {
        const nested=firstRendered(records(cell.blocks));
        if(nested) return nested;
      }
    }
    return undefined;
  };
  const blocks=records(word.blocks);
  for (const s of records(word.sections)) {
    const first=firstRendered(blocks.slice(numeric(s.startBlockIndex),numeric(s.endBlockIndex)));
    if(first) add('section',first);
  }
  for(const b of records(word.bookmarks)) add('bookmark',stringValue(b.startParagraphId),numeric(b.startOffset),stringValue(b.name));
  for(const c of records(word.comments)) add('comment',stringValue(c.startParagraphId),numeric(c.startOffset),stringValue(c.text),stringValue(c.id));
  const kinds=opt(['page','页','Page'],['section','节','Section'],['line','行','Line'],['bookmark','书签','Bookmark'],
    ['comment','批注','Comment'],['footnote','脚注','Footnote'],['endnote','尾注','Endnote']);
  function locations(kind:string) {
    if(kind==='line' && !items.line) {
      items.line=[];
      for(const p of paragraphs) {
        const id=p.dataset.paragraph, lines=visibleLines(p);
        if (!id) continue;
        if (!lines.length) { add('line',id,wordFragmentStart(p)); continue }
        const range=document.createRange(), walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        let line=0;
        while(line<lines.length && walker.nextNode()) {
          const node=walker.currentNode;
          if(!(node instanceof Text))continue;
          if(node.parentElement?.closest('button,[aria-hidden=true],rt,[hidden]')) continue;
          let start=0;
          while(line<lines.length && start<node.length) {
            range.setStart(node,start);range.setEnd(node,node.length);
            if(range.getBoundingClientRect().bottom<itemAt(lines, line)-1) break;
            let lo=start, hi=node.length-1;
            while(lo<hi) {
              const mid=(lo+hi)>>1;
              range.setStart(node,mid);range.setEnd(node,mid+1);
              if(range.getBoundingClientRect().bottom<itemAt(lines, line)-1) lo=mid+1;
              else hi=mid;
            }
            add('line',id,wordSourceOffset(p,{node,offset:lo}),node.data.slice(lo,lo+32));
            line++;start=lo+1;
          }
        }
      }
    }
    return items[kind]??[];
  }
  for(const anchors of [bookmarks,comments]) {
    anchors.sort((a,b)=>(order.get(a.id) ?? Infinity)-(order.get(b.id) ?? Infinity) || a.offset-b.offset);
  }
  function resolve(d:Record<string,string>) {
    const kind=d.kind ?? 'page', targets=locations(kind);
    const input=d.value?.trim().replace(/^−/u,'-');
    if(!input) return targets[Number(d.choice?.split('-')[1])];
    if(kind==='bookmark' && !/^[+-]?\d+$/u.test(input)) return targets.find(t=>t.name===input);
    if(!/^[+-]?\d+$/u.test(input)) return;
    const n=Number(input), relative=/^[+-]/u.test(input);
    if(kind==='page') {
      const page=position(current.id,current.offset)?.page??current.page;
      return targets.find(t=>t.page===(relative?page+n:n));
    }
    const here=order.get(current.id)??-1;
    if (!relative) return targets[n-1];
    // A thread and its replies share an anchor. Use the actual selected
    // comment when stepping within the modeless locator.
    const active=kind==='comment' && current.comment!==undefined
      ? targets.findIndex(t=>t.comment===current.comment) : -1;
    if (active>=0) return targets[active+n];
    const index=targets.findLastIndex(t=>(order.get(t.id) ?? Infinity)<here || t.id===current.id && t.offset<=current.offset);
    const previous=targets[index];
    const between=previous && (previous.id!==current.id || previous.offset!==current.offset);
    const anchor=['bookmark','comment','footnote','endnote'].includes(kind);
    return targets[index+n+(anchor && between && n<0 ? 1 : 0)];
  }
  return {kinds,locations,resolve};
}

export function wordGoTo(tools:OfficeTools,anchor:HTMLElement,word:Fields,pages:HTMLElement[],current:Point,go:(to:WordLocation)=>void,cancel:()=>void) {
  const {kinds,locations,resolve}=destinations(word,pages,current);
  let destination:WordLocation|undefined;
  const title:Caption=['定位','Go to'];
  openWordSettings(tools,anchor,title,[{name:title,fields:[
    {key:'kind',title:['定位目标','Target'],value:'page',options:kinds,link:()=>({value:'',choice:''})},
    {key:'value',title:['编号、名称或相对偏移','Number, name or relative offset'],value:'',link:()=>({choice:''})},
    {key:'choice',title:['候选位置','Locations'],value:'',link:()=>({value:''}),choices:d=>[
      ['', ['输入编号或选择位置','Type a number or choose']] as const,
      ...locations(d.kind ?? 'page').slice(0,500).map((item,i)=>{
        const name=(d.kind==='page'?item.page:i+1)+' · '+item.name.slice(0,38);
        return [d.kind+'-'+i,[name,name]] as const;
      })]},
  ]}],d=>{
    const found=resolve(d);
    if (!found) throw new Error(tools.label(['找不到该位置，请检查范围或名称。','No such location. Check the range or name.']));
    destination=found;
    return undefined;
  },(node,d)=>{
    const found=resolve(d);
    node.textContent = (found?'P'+found.page+' · '+found.name:tools.label(['可用位置','Locations'])+' · '+locations(d.kind ?? 'page').length)+'    +2 / −1';
  },()=>{ if(destination) go(destination); else cancel() });
}

// Non-modal Go To tab in the ribbon finder. Rebuild positions on submit so
// relative navigation uses the last destination, even after a page reflow.
export function wordGoToPanel(tools:OfficeTools, source:()=>{word:Fields;pages:HTMLElement[];current:Point},
  go:(to:WordLocation)=>void, remembered:Map<string,string>) {
  const form=element('form','word-advanced-form word-find-goto');
  const kind=element('select');
  const value=input(tools.label(['编号、名称或相对偏移','Number, name or relative offset']));
  const message=element('output');
  message.setAttribute('role','status');
  const setup=()=>{
    const {word,pages,current}=source();
    return destinations(word,pages,current);
  };
  kind.name='kind';
  value.name='value';
  kind.setAttribute('aria-label',tools.label(['定位目标','Target']));
  for(const [key,title] of setup().kinds) kind.add(new Option(tools.label(title),key));
  const focus=()=>{value.focus();value.select()};
  const load=()=>{
    value.value=remembered.get(kind.value)??'';
    value.placeholder=tools.label(kind.value==='page'?['输入页号','Enter page number']:['编号或名称','Number or name']);
    message.textContent=tools.label(['使用 +1 或 −1 相对定位','Use +1 or −1 for relative movement']);
    focus();
  };
  kind.onchange=load;
  const apply=button(tools.label(['定位','Go to']),()=>{},undefined,'primary-button');
  apply.type='submit';
  form.append(kind,value,message,apply);
  value.addEventListener('keydown', event=>{
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    form.requestSubmit();
  });
  form.onsubmit=event=>{
    event.preventDefault();
    const target=setup().resolve({kind:kind.value,value:value.value.trim(),choice:''});
    if(target) {
      remembered.set(kind.value,value.value.trim());
      go(target);
      message.textContent='P'+target.page+' · '+target.name;
    } else message.textContent=tools.label(['找不到该位置，请检查范围或名称。','No such location. Check the range or name.']);
    focus();
  };
  return {form,load};
}
