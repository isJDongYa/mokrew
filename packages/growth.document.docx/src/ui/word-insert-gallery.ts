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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

// One roving Tab stop for a full row of categories. Keep focus with the
// chosen category when its result grid and secondary filters are replaced.
export function galleryTabs(label:string, titles:string[], select:(index:number)=>void) {
  const row=element('div','word-insert-tabs');
  row.setAttribute('role','tablist');
  row.setAttribute('aria-label',label);
  const tabs=titles.map((title,index)=>{
    const tab=button(title,()=>{
      mark(index);
      tab.focus({preventScroll:true});
      select(index);
    });
    tab.setAttribute('role','tab');
    tab.addEventListener('keydown',event=>{
      const next=event.key==='ArrowRight'?(index+1)%tabs.length:event.key==='ArrowLeft'?(index+tabs.length-1)%tabs.length:
        event.key==='Home'?0:event.key==='End'?tabs.length-1:undefined;
      if(next===undefined || event.isComposing)return;
      event.preventDefault();
      tabs[next]?.click();
    });
    return tab;
  });
  function mark(current:number) {
    tabs.forEach((tab,i)=>{
      tab.setAttribute('aria-selected',String(current===i));
      tab.tabIndex=current===i?0:-1;
    });
  }
  row.append(...tabs);
  mark(0);
  return {row,mark};
}

export function insertGallery(tools:OfficeTools,anchor:HTMLElement,kind:'icons'|'boxes',caption:Caption,searchLabel:Caption){
  const panel=element('div','menu word-insert-gallery');
  panel.dataset.wordGallery=kind;
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',tools.label(caption));
  const header=element('div','word-insert-header');
  const search=input(tools.label(searchLabel),'','search');
  const grid=element('div','word-insert-grid');
  grid.setAttribute('role','group');
  grid.setAttribute('aria-label',tools.label(['本机预设','Local presets']));
  const empty=element('div','word-insert-empty');
  empty.setAttribute('role','status');
  const footer=element('div','word-insert-footer');
  header.append(search);
  panel.append(header,grid,empty,footer);
  let tiles:HTMLButtonElement[]=[];
  let highlight:(index:number)=>void=()=>{};
  const activate=(i:number,focus=false)=>{
    if(!tiles[i])return;
    for(const [index,tile] of tiles.entries()){
      tile.tabIndex=index===i?0:-1;
      if(tile.nextElementSibling instanceof HTMLButtonElement && tile.parentElement!==grid)tile.nextElementSibling.tabIndex=tile.tabIndex;
    }
    highlight(i);
    if(focus){
      tiles[i].focus({preventScroll:true});
      tiles[i].scrollIntoView({block:'nearest',inline:'nearest',behavior:'instant'});
      // Include the first and last row's focus padding in keyboard navigation.
      if (i===0) grid.scrollTop=0;
      else if (i===tiles.length-1) grid.scrollTop=grid.scrollHeight;
    }
  };
  const show=(items:HTMLButtonElement[],message:Caption,onHighlight?:(index:number)=>void,cell?:(tile:HTMLButtonElement,index:number)=>HTMLElement)=>{
    tiles=items;
    highlight=onHighlight??(()=>{});
    grid.replaceChildren(...(cell?tiles.map(cell):tiles));
    grid.scrollTop=0;
    grid.hidden=tiles.length===0;
    empty.hidden=!grid.hidden;
    empty.textContent=tools.label(message);
    tiles.forEach((tile,index)=>{
      tile.tabIndex=-1;
      tile.addEventListener('focus',()=>activate(index));
      tile.addEventListener('pointermove',()=>{
        if(tile.tabIndex!==0)activate(index,grid.contains(document.activeElement));
      });
    });
    activate(0);
  };
  grid.addEventListener('keydown',event=>{
    if(event.isComposing || !(event.target instanceof HTMLButtonElement))return;
    const i=tiles.indexOf(event.target);
    if(i<0)return;
    const columns=getComputedStyle(grid).gridTemplateColumns.split(' ').length;
    const next:Record<string,number>={ArrowUp:i-columns,ArrowDown:i+columns,ArrowLeft:i-1,ArrowRight:i+1,Home:0,End:tiles.length-1};
    const position=next[event.key];
    if(position===undefined)return;
    event.preventDefault();
    activate(Math.max(0,Math.min(tiles.length-1,position)),true);
  });
  search.addEventListener('keydown',event=>{
    if(event.isComposing)return;
    if(event.key==='Enter')event.preventDefault();
    if(event.key==='ArrowDown' && tiles.length){event.preventDefault();activate(0,true)}
  });
  panel.addEventListener('keydown',event=>{
    event.stopPropagation();
    if(event.key!=='Tab')return;
    const controls=[...panel.querySelectorAll<HTMLElement>('button:enabled,input,select')].filter(n=>n.tabIndex>=0 && n.getClientRects().length);
    if(document.activeElement!==(event.shiftKey?controls[0]:controls.at(-1)))return;
    event.preventDefault();
    (event.shiftKey?controls.at(-1):controls[0])?.focus();
  });
  const open=()=>{
    const rect=anchor.getBoundingClientRect();
    // The ribbon may condense the group while a gallery is open.
    const origin={get x(){return Math.min(rect.x,window.innerWidth-16)},get y(){return Math.min(rect.y,window.innerHeight-16)},
      width:rect.width,height:rect.height};
    tools.app.popups.open(origin,panel,true,false,'bottom',()=>anchor.setAttribute('aria-expanded','false'));
    anchor.setAttribute('aria-expanded','true');
  };
  return {panel,header,search,grid,show,footer,open};
}
