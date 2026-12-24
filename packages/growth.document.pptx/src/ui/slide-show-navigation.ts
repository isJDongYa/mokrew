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
import type { ShowTool } from './slide-show-ink.js';
import { menuRect } from '@mokrew/workbench/workbench';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

interface ShowControls {
  dialog: HTMLDialogElement;
  stage: HTMLElement;
  viewport: HTMLElement;
  slides: Fields[];
  all: Fields[];
  local: (label: Caption) => string;
  position: () => number;
  jump: (index: number, restore?: boolean) => void;
  forward: HTMLButtonElement;
  previous: HTMLButtonElement;
  hideInk: HTMLButtonElement;
  timer: () => ShowTool[];
  viewTools: () => ShowTool[];
  focusTarget: () => HTMLElement;
  pens: () => ShowTool[];
  focus: () => ShowTool[];
  black: HTMLButtonElement;
  white: HTMLButtonElement;
  canPause: () => boolean;
  paused: () => boolean;
  pause: (value: boolean) => void;
  end: () => void;
  thumbnail: (slide: Fields) => HTMLElement;
  routes: {name: string; pages: Fields[]}[];
  nested: () => boolean;
  route: (pages?: Fields[]) => void;
}
type Entry = ShowTool & { shortcut?: string };
type Point = { x: number; y: number };
type Layer = { panel: HTMLElement; anchor?: HTMLElement; cleanup?: () => void };

function title(page: Fields) {
  const objects = records(page.elements);
  const heading = objects.find(item => ['title', 'ctrTitle'].includes(stringValue(object(item.placeholder).type)));
  return (stringValue(heading?.text) || stringValue(page.name) || stringValue(objects.find(item => item.text)?.text))
    .replace(/\s+/gu,' ').trim().slice(0,120);
}

// A modal show owns its menus. Putting them in the editor overlay would leave
// them inert behind the native dialog, and could leak controls to the audience.
export function slideShowNavigation(config: ShowControls) {
  const { dialog, stage, viewport, slides, all, local, position, jump, forward, previous, hideInk, black, white } = config;
  const layers: Layer[] = [];
  const screen = element('div', 'office-show-popup');
  const numberBox = element('output', 'office-show-number');
  const pages = new Map(all.map((item,i) => [item,i+1]));
  const pageNo = (index: number) => pages.get(itemAt(slides, index));
  const visits: number[] = [];
  const back: number[] = [];
  let returning = false;
  let hover: number | undefined;
  let digits = '';
  let zoom = false;
  let selectedPage: number | undefined;
  let resetDigits: number | undefined;

  function resetNumber() {
    window.clearTimeout(resetDigits);
    digits = '';
    numberBox.remove();
  }
  function dismiss(depth = 0, focus = true) {
    window.clearTimeout(hover);
    const anchor = layers[depth]?.anchor;
    for (const layer of layers.splice(depth)) {
      layer.cleanup?.();
      layer.panel.remove();
      layer.anchor?.setAttribute('aria-expanded','false');
    }
    if (!layers.length) screen.remove();
    if (focus) (anchor ?? config.focusTarget()).focus({ preventScroll:true });
  }
  function unzoom() {
    zoom = false;
    viewport.style.removeProperty('transform-origin');
    viewport.style.removeProperty('transform');
    delete stage.dataset.showZoom;
  }
  function changed(from: number | undefined, to: number) {
    dismiss(0, false);
    resetNumber();
    unzoom();
    if (from !== undefined && from !== to && !returning) {
      back.push(from);
      if (back.length > 256) back.shift();
    }
    returning = false;
    if (visits.at(-1) !== to) visits.push(to);
    if (visits.length > 256) visits.shift();
  }
  function locate(index: number, restore = false) {
    selectedPage = index;
    jump(index, restore);
    stage.focus({preventScroll:true});
  }
  const previousView = () => {
    const last = back.pop();
    if (last === undefined) return;
    returning = true;
    locate(last,true);
  };
  function option(index: number): Entry {
    const page = itemAt(slides, index);
    const duplicate = slides.indexOf(page) !== slides.lastIndexOf(page);
    const label = String(pageNo(index))+' · '+(title(page)||local(['无标题','Untitled']))
      +(duplicate ? ' · '+local(['位置','Position'])+' '+String(index+1) : '');
    return { label, disabled: index===position(), run:()=>locate(index) };
  }

  function panel(label: string) {
    dismiss(0,false);
    const card = element('div','office-show-card');
    card.setAttribute('role','dialog');
    card.setAttribute('aria-modal','true');
    card.setAttribute('aria-label',label);
    const close = button(local(['关闭','Close']),()=>dismiss(),'x');
    card.append(element('strong','',label),close);
    layers.push({panel:card});
    screen.append(card);
    dialog.append(screen);
    close.focus();
    return card;
  }
  const helpLabel = local(['放映帮助','Slide show help']);
  function help() {
    const card = panel(helpLabel);
    const list = element('dl');
    const commands: [Caption,string][] = [
      [['下一步','Next step'],local(['左键','Left click'])+'  →  ↓  N  Enter  Space  Page Down'],
      [['上一步','Previous step'],'←  ↑  P  Backspace  Page Up'],
      [['定位幻灯片','Go to slide'],local(['页码 + Enter','Number + Enter'])],
      [['第一张、最后一张','First, last'],'Home  End'],
      [['黑屏、白屏','Black, white'],'B  W'],
      [['快捷菜单','Context menu'],local(['右键 / Shift + F10','Right-click / Shift + F10'])],
      [['帮助','Help'],'F1'],
      [['关闭浮层或结束放映','Dismiss or end show'],'Esc'],
    ];
    for (const [caption,keys] of commands) list.append(element('dt','',local(caption)),element('dd','',keys));
    card.append(list);
  }
  const browseLabel=local(['幻灯片漫游','Browse slides']);
  function browse() {
    const card=panel(browseLabel);
    const grid=element('div','office-show-browser');
    const observer=new IntersectionObserver(entries=>{
      for (const entry of entries) {
        if (!entry.isIntersecting || !entry.target.isConnected) continue;
        const node=entry.target;
        if (!(node instanceof HTMLElement)) continue;
        observer.unobserve(node);
        const page=slides[Number(node.dataset.showPosition)];
        if (!page) continue;
        const thumb=config.thumbnail(page);
        thumb.inert=true;
        thumb.setAttribute('aria-hidden','true');
        node.prepend(thumb);
      }
    },{root:card,rootMargin:'100px'});
    itemAt(layers, 0).cleanup=()=>observer.disconnect();
    card.append(grid);
    for (let i=0;i<slides.length;i++) {
      const choice=option(i);
      const node=button(choice.label,()=>{
        dismiss();
        if (i!==position()) locate(i);
      });
      node.dataset.showPosition=String(i);
      if (i===position()) node.setAttribute('aria-current','page');
      grid.append(node);
      observer.observe(node);
    }
    const selected=grid.querySelector<HTMLButtonElement>('[aria-current="page"]');
    selected?.scrollIntoView({block:'nearest'});
    selected?.focus({preventScroll:true});
  }
  function entries(point: Point, image?: HTMLImageElement): Entry[] {
    const here = position();
    const target = viewport.getBoundingClientRect();
    const left = (point.x-target.left)/target.width, top = (point.y-target.top)/target.height;
    return [
      {label:local(['下一页','Next slide']),run:()=>forward.click(),disabled:forward.disabled||forward.getAttribute('aria-label')===local(['结束放映','End show'])},
      {label:local(['上一页','Previous slide']),run:()=>previous.click(),disabled:previous.disabled},
      {label:local(['第一页','First slide']),run:()=>locate(0),disabled:here===0,shortcut:'Home'},
      {label:local(['最后一页','Last slide']),run:()=>locate(slides.length-1),disabled:here===slides.length-1,shortcut:'End'},
      {label:local(['定位','Go to']),children:()=>[
        {label:browseLabel,run:browse},
        {label:local(['按标题','By title']),children:()=>slides.map((_,i)=>option(i))},
        {label:local(['以前查看过的','Previously viewed']),disabled:visits.length<2,
          children:()=>[...new Set([...visits].reverse())].filter(i=>i!==position()).map(option)},
        {label:local(['回退','Go back']),run:previousView,disabled:!back.length},
        config.nested() ? {label:local(['返回原放映','Return to show']),run:()=>config.route()}
          : {label:local(['自定义放映','Custom show']),disabled:!config.routes.length,
              children:()=>config.routes.map(route=>({label:route.name,disabled:!route.pages.length,run:()=>config.route(route.pages)}))},
      ]},
      {label:local(zoom?['还原倍率','Reset zoom']:['放大','Zoom in']),disabled:!zoom&&(left<0||left>1||top<0||top>1),run:()=>{
        if (zoom) { unzoom();return }
        zoom=true;
        stage.dataset.showZoom='';
        viewport.style.transformOrigin='0 0';
        viewport.style.transform='translate('+Math.max(-100,Math.min(0,50-200*left))+'%, '+Math.max(-100,Math.min(0,50-200*top))+'%) scale(2)';
      }},
      {label:local(['图片预览','Preview image']),disabled:!image?.naturalWidth,run:()=>{
        if (!image?.naturalWidth) return;
        const card=panel(local(['图片预览','Preview image']));
        const copy=element('img');
        copy.src=image.currentSrc || image.src;
        copy.alt=image.alt;
        card.append(copy);
      }},
      {label:local(['墨迹画笔','Ink pen']),split:true,children:config.pens},
      {label:local(['演示焦点','Presentation focus']),children:config.focus},
      {label:local(['屏幕','Screen']),children:()=>[
        {label:local(['黑屏','Black screen']),shortcut:'B',run:()=>black.click()},
        {label:local(['白屏','White screen']),shortcut:'W',run:()=>white.click()},
        {label:local(['暂停','Pause']),disabled:config.paused()||!config.canPause(),run:()=>config.pause(true)},
        {label:local(['继续执行','Resume']),disabled:!config.paused(),run:()=>config.pause(false)},
        {label:hideInk.getAttribute('aria-label')??local(['隐藏墨迹','Hide ink']),run:()=>hideInk.click()},
      ]},
      ...config.viewTools(),
      {label:local(['倒计时','Countdown']),split:true,children:config.timer},
      {label:helpLabel,run:help,shortcut:'F1'},
      {label:local(['结束放映','End show']),run:config.end,shortcut:'Esc'},
    ];
  }
  function menu(items: Entry[], point: Point, anchor?: HTMLElement, focus = true) {
    const depth = layers.length;
    const list = element('div','menu office-show-menu');
    const children: HTMLButtonElement[] = [];
    list.setAttribute('role','menu');
    list.setAttribute('aria-label',anchor?.getAttribute('aria-label') ?? local(['放映快捷菜单','Slide show menu']));
    for (const item of items) {
      const showChild = (keyboard: boolean) => {
        if (row.disabled || !item.children) return;
        dismiss(depth+1,false);
        row.setAttribute('aria-expanded','true');
        menu(item.children(),point,row,keyboard);
      };
      if (item.split) list.append(element('hr','menu-separator'));
      const row = button(item.label,()=>{
        if (item.children) {showChild(true);return}
        dismiss();
        item.run?.();
      });
      row.setAttribute('role',item.selected===undefined?'menuitem':'menuitemradio');
      if (item.selected!==undefined) row.setAttribute('aria-checked',String(item.selected));
      if (item.selected) row.prepend(icon('check'));
      if (item.color) {
        const swatch=element('span','office-show-swatch');
        swatch.style.background=item.color;
        row.prepend(swatch);
      }
      row.disabled = !!item.disabled;
      if (item.shortcut) row.append(element('kbd','shortcut',item.shortcut));
      if (item.children) {
        row.setAttribute('aria-haspopup','menu');
        row.setAttribute('aria-expanded','false');
        row.append(icon('chevron-right'));
      }
      row.addEventListener('pointerenter',()=>{
        window.clearTimeout(hover);
        hover=window.setTimeout(()=>{
          if (!row.isConnected || !row.matches(':hover')) return;
          if (item.children) showChild(false);
          else dismiss(depth+1,false);
        },180);
      });
      list.append(row);
      if (!row.disabled) children.push(row);
    }
    screen.append(list);
    layers.push({panel:list,...optionalField('anchor', anchor)});
    const parent=anchor?.parentElement?.getBoundingClientRect();
    const source=anchor && parent ? { x:parent.left,y:anchor.getBoundingClientRect().top,width:parent.width,height:anchor.offsetHeight }
      : {...point,width:0,height:0};
    const area=menuRect(source,{width:list.scrollWidth+2,height:list.scrollHeight+2},
      {x:0,y:0,width:innerWidth,height:innerHeight},{point:!anchor,side:anchor?'right':'bottom',gap:3,padding:6});
    Object.assign(list.style,{left:area.x+'px',top:area.y+'px',maxWidth:area.width+'px',maxHeight:area.height+'px'});
    list.addEventListener('keydown',event=>{
      const index=children.findIndex(node => node === document.activeElement);
      if (event.key==='Enter'||event.key===' ') {
        if (!event.repeat) children[index]?.click();
      } else if (event.key==='ArrowRight') {
        if (children[index]?.hasAttribute('aria-haspopup')) children[index].click();
      } else if (event.key==='ArrowLeft'||event.key==='Escape') {
        // Hover can open a deeper layer without moving keyboard focus.
        dismiss(Math.max(depth,layers.length-1));
      } else if (event.key==='Home') children[0]?.focus();
      else if (event.key==='End') children.at(-1)?.focus();
      else if (['ArrowUp','ArrowDown','Tab'].includes(event.key)) {
        const delta=event.key==='ArrowUp'||event.key==='Tab'&&event.shiftKey?-1:1;
        children[(index+delta+children.length)%children.length]?.focus();
      } else return;
      event.preventDefault();
      event.stopPropagation();
    });
    if (focus) children[0]?.focus({preventScroll:true});
  }

  function open(point: Point, image?: HTMLImageElement) {
    dismiss(0,false);
    resetNumber();
    dialog.append(screen);
    menu(entries(point,image),point);
  }
  dialog.addEventListener('contextmenu',event=>{
    if (!(event.target instanceof Element) || !event.target.closest('.office-slide-presenter')) return;
    event.preventDefault();
    open({x:event.clientX,y:event.clientY});
  });
  stage.addEventListener('contextmenu',event=>{
    if (!(event.target instanceof Element) || event.target.closest('video,audio')) return;
    event.preventDefault();
    const object = event.target.closest('[data-presentation-shape]');
    const image = object?.querySelector<HTMLImageElement>('img.preview-image') ?? undefined;
    open({x:event.clientX,y:event.clientY},image);
  });
  screen.addEventListener('pointerdown',event=>{
    if (event.target===screen) {event.preventDefault();dismiss()}
  });
  screen.addEventListener('contextmenu',event=>event.preventDefault());
  function onKey(event: KeyboardEvent) {
    const key = event.key;
    if (layers.length) {
      if (key==='Escape') {event.preventDefault();dismiss(layers.length-1)}
      else if (key==='Tab' && itemAt(layers, 0).panel.getAttribute('role')==='dialog') {
        const targets=[...itemAt(layers, 0).panel.querySelectorAll<HTMLElement>('button:enabled,input:enabled')].filter(n=>!n.closest('[inert]'));
        const index=targets.findIndex(node => node === document.activeElement);
        targets[(index+(event.shiftKey?-1:1)+targets.length)%targets.length]?.focus();
        event.preventDefault();
      }
      return true;
    }
    if (key==='Escape' && (digits || zoom)) {
      event.preventDefault();
      if (digits) resetNumber(); else unzoom();
      return true;
    }
    const target = event.target instanceof Element ? event.target : null;
    if (event.ctrlKey||event.metaKey||event.altKey||target?.closest?.('select, input, textarea, [contenteditable=true], audio, video')) return false;
    if (event.shiftKey && key==='F10' || key==='ContextMenu') {
      event.preventDefault();
      const {left,top,width,height} = config.focusTarget().getBoundingClientRect();
      open({x:left+width/2,y:top+height/2});
      return true;
    }
    if (key==='F1') {event.preventDefault();help();return true}
    if (/^[0-9]$/u.test(key)||digits&&key==='Backspace') {
      event.preventDefault();
      if (!event.repeat) digits=key==='Backspace'?digits.slice(0,-1):(digits+key).slice(0,8);
      if (!digits) resetNumber();
      else {
        numberBox.value=digits;
        dialog.append(numberBox);
        window.clearTimeout(resetDigits);
        resetDigits=window.setTimeout(resetNumber,5000);
      }
      return true;
    }
    if (digits && key==='Enter') {
      event.preventDefault();
      const index=slides.findIndex((_,i)=>pageNo(i)===Number(digits));
      resetNumber();
      if (index!==-1) locate(index);
      return true;
    }
    if (key==='Home'||key==='End') {
      event.preventDefault();
      if (!event.repeat) locate(key==='Home'?0:slides.length-1);
      return true;
    }
    return false;
  }
  function confirmInk(finish:(keep:boolean)=>void) {
    const paused=config.paused();
    if (!paused) config.pause(true);
    const card=panel(local(['是否保留放映墨迹？','Keep slideshow ink?']));
    itemAt(layers, 0).cleanup=()=>{ if (!paused) config.pause(false) };
    const choice=(keep:boolean)=>{dismiss();finish(keep)};
    const row=element('div','office-row');
    const retain=button(local(['保留墨迹','Keep ink']),()=>choice(true),undefined,'primary-button');
    row.append(button(local(['放弃墨迹','Discard ink']),()=>choice(false)),retain);
    card.append(row);
    retain.focus();
  }
  const save=()=>({visits:[...visits],back:[...back],selectedPage});
  function restore(state?: ReturnType<typeof save>) {
    visits.splice(0,visits.length,...state?.visits??[]);
    back.splice(0,back.length,...state?.back??[]);
    selectedPage=state?.selectedPage;
    returning=false;
  }
  return { changed, onKey, save, restore, confirmInk, selected:()=>selectedPage, dispose() { dismiss(0,false); resetNumber(); unzoom() } };
}

// Only resume players and animations which this control paused. A clip that
// was already paused by its own transport must stay paused.
export function slideShowPause(viewport: HTMLElement, cue: HTMLMediaElement, advance: {pause():void;resume():void}) {
  const media = new Set<HTMLMediaElement>();
  const motions = new Set<Animation>();
  let frozen = false;
  const playing = () => [cue,...viewport.querySelectorAll<HTMLMediaElement>('video, audio')].filter(item=>!item.paused && !item.ended);
  const moving = () => viewport.getAnimations({subtree:true}).filter(item=>item.playState==='running');
  const hold = (element: HTMLMediaElement) => { media.add(element); element.pause() };
  function late(event: Event) {
    const target = event.target;
    if (frozen && target instanceof HTMLMediaElement && !target.paused) hold(target);
  }
  function reset() {
    frozen=false;
    media.clear();
    motions.clear();
    viewport.removeEventListener('play',late,true);
    cue.removeEventListener('play',late);
  }
  function suspend(value: boolean) {
    if (value===frozen) return;
    frozen=value;
    if (value) {
      advance.pause();
      viewport.addEventListener('play',late,true);
      cue.addEventListener('play',late);
      playing().forEach(hold);
      moving().forEach(a=>{motions.add(a);a.pause()});
    } else {
      for (const animation of motions) if (animation.playState==='paused') animation.play();
      for (const item of media) if (item.isConnected && item.hasAttribute('src')) void item.play().catch(()=>{});
      advance.resume();
      reset();
    }
  }
  return { reset, suspend, active:()=>playing().length>0 || moving().length>0 };
}
