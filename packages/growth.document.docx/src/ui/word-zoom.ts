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
import { itemAt } from '@mokrew/contracts/field-values';
import { wordMenuBranch } from './word-native-menu.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

import type { PageZoomControls, ZoomChoice } from '@mokrew/document/ui/document-pages';

type PageZoom = {
  read: () => { mode: ZoomChoice | 'natural'; percent: number };
  preview:(mode: ZoomChoice)=>number;
  apply: (mode: ZoomChoice, layout?:'single'|'spread') => void;
};

// The status bar, wheel and ribbon share one controller per open document.
const zooms = new WeakMap<HTMLElement,PageZoom>();
function bindWordZoom(root:HTMLElement, zoom:PageZoom, signal:AbortSignal) {
  zooms.set(root,zoom);
  signal.addEventListener('abort',()=>{
    if (zooms.get(root)===zoom) zooms.delete(root);
  },{once:true});
}

export function wordZoomTools(tools:OfficeTools, root:HTMLElement) {
  const label=(c:Caption)=>tools.label(c);
  const available=zooms.has(root);
  const action=(caption:Caption,icon:string,value:ZoomChoice,layout?:'single'|'spread')=>
    tools.action(caption,icon,()=>{
      // A compact zoom group can also be opened by command search.
      // Close it before reflow removes its anchor and leaves a backdrop.
      tools.app.popups.closeAll();
      zooms.get(root)?.apply(value,layout);
    },{disabled:!available});
  const show=tools.action(['显示比例','Zoom'],'zoom-in',owner=>{
    const zoom=zooms.get(root);
    if (!zoom) return;
    const current=zoom.read();
    const dialog=element('dialog','word-settings word-zoom-dialog');
    const heading=label(['显示比例','Zoom']);
    dialog.setAttribute('aria-label',heading);
    const form=element('form');
    const options=element('div','word-zoom-options');
    const preview=element('div','word-zoom-preview');
    const ratio=element('output');
    const sample=element('span','',label(['正文示例 Aa','Sample Aa']));
    const frame=element('div');
    frame.append(sample);
    preview.append(frame,ratio);
    const entry=input(label(['百分比','Percent']),String(Math.min(500,Math.max(10,current.percent))),'number');
    entry.min='10';entry.max='500';entry.step='1';entry.required=true;
    const choices: [ZoomChoice,Caption][]=[
      [200,['200%','200%']],[150,['150%','150%']],[125,['125%','125%']],[100,['100%','100%']],[75,['75%','75%']],
      ['width',['页宽','Page width']],['text',['文字宽度','Text width']],['page',['整页','Whole page']],
    ];
    options.setAttribute('role','radiogroup');
    options.setAttribute('aria-label',heading);
    let choice=current.mode==='natural'?current.percent:current.mode;
    let manual=!choices.some(([v])=>v===choice);
    const buttons=choices.map(([v,title])=>{
      const radio=button(label(title),()=>{
        choice=v;
        manual=false;
        refresh();
      });
      radio.setAttribute('role','radio');
      return radio;
    });
    function refresh() {
      const valid=!manual||entry.checkValidity();
      const percent=valid?zoom?.preview(choice):undefined;
      sample.hidden=!valid;
      sample.style.fontSize=(percent??100)*.16+'px';
      ratio.value=valid?percent+'%':label(['请输入 10 到 500 的整数','Enter a whole number from 10 to 500']);
      buttons.forEach((b,i)=>{
        const checked=!manual && itemAt(choices, i)[0]===choice;
        b.setAttribute('aria-checked',String(checked));
        b.tabIndex=checked || manual && i===0?0:-1;
      });
    }
    // Presets are mutually exclusive with the percentage stepper. Retain its
    // own draft so toggling a preset never overwrites a previously typed value.
    entry.oninput=()=>{manual=true;choice=entry.valueAsNumber;refresh()};
    options.addEventListener('keydown',event=>{
      const i=buttons.findIndex(button=>button===event.target);
      if (i<0 || !['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      const next=itemAt(buttons, (i+buttons.length+(['ArrowLeft','ArrowUp'].includes(event.key)?-1:1))%buttons.length);
      next.click();
      next.focus();
    });
    refresh();
    options.append(...buttons);
    const footer=element('div','word-settings-footer');
    const ok=button(label(['确定','OK']),()=>{},undefined,'primary-button');
    ok.type='submit';
    footer.append(button(label(['取消','Cancel']),()=>dialog.close()),ok);
    form.append(element('h2','',heading),options,field(label(['百分比（10–500）','Percent (10–500)']),entry),preview,footer);
    dialog.append(form);
    form.noValidate=true;
    form.onsubmit=e=>{
      e.preventDefault();
      if (manual && !entry.reportValidity()) return;
      if (zooms.get(root)===zoom) zoom.apply(choice);
      dialog.close();
    };
    dialog.onclose=()=>dialog.remove();
    tools.app.popups.closeAll();
    (owner.closest('.document-pane')??document.body).append(dialog);
    dialog.showModal();
    entry.select();
  },{disabled:!available});
  show.setAttribute('aria-haspopup','dialog');
  wordMenuBranch(show,(section,activate)=>[{section,label:label(['显示比例…','Zoom…']),run:()=>activate(show)}]);
  return [tools.primary(show),tools.rows([action(['100%','100%'],'ratio',100),action(['单页','One page'],'maximize-2','page','single')],
    [action(['页宽','Page width'],'move-horizontal','width'),action(['多页','Multiple pages'],'book-open','page','spread')])];
}

// Keep the range's value in real percentage points for assistive technology
// and keyboard input. A pointer gets equal space on either side of 100%.
function wordZoomBar(slider:HTMLInputElement,change:(value:number)=>void) {
  const rail=element('span','word-zoom-rail');
  const thumb=element('span','word-zoom-thumb');
  const low=Number(slider.min),high=Number(slider.max);
  rail.append(slider,thumb);
  const position=(percent:number)=>{
    const delta=percent-100;
    const ratio=Math.max(0,Math.min(1,.5+.5*delta/(delta<0?100-low:high-100)));
    rail.style.setProperty('--word-zoom-fraction',String(ratio));
  };
  const move=(event:PointerEvent)=>{
    const bounds=slider.getBoundingClientRect();
    const radius=thumb.offsetWidth/2;
    const x=event.clientX-bounds.left-bounds.width/2;
    const fraction=Math.max(-1,Math.min(1,x/Math.max(1,bounds.width/2-radius)));
    change(Math.abs(x)<1.5?100:Math.round(100+fraction*(x<0?100-low:high-100)));
  };
  slider.addEventListener('pointerdown',event=>{
    if (!event.isPrimary || event.button!==0) return;
    event.preventDefault();
    slider.focus({preventScroll:true});
    slider.setPointerCapture(event.pointerId);
    move(event);
  });
  slider.addEventListener('pointermove',event=>{if(slider.hasPointerCapture(event.pointerId))move(event)});
  slider.addEventListener('pointerup',event=>{
    if (!slider.hasPointerCapture(event.pointerId)) return;
    move(event);
    slider.releasePointerCapture(event.pointerId);
  });
  return {rail,position};
}

function mountWordZoomStatus(app:OfficeTools['app'],tools:HTMLElement,toolbar:HTMLElement,
  entry:HTMLInputElement,slider:HTMLInputElement,smaller:HTMLButtonElement,larger:HTMLButtonElement,
  zoom:PageZoom,signal:AbortSignal) {
  bindWordZoom(toolbar, zoom, signal);
  const label=(caption:Caption)=>caption[app.language.startsWith('zh')?0:1];
  const fit=button(label(['最佳显示比例','Best fit']),()=>zoom.apply('width'),'scan');
  const arrow=button(label(['显示比例菜单','Zoom menu']),()=>open(arrow),'chevron-down');
  const picker=element('span','word-status-zoom');
  const track=element('span','word-status-track');
  const {rail,position}=wordZoomBar(slider,value=>zoom.apply(value));
  for (const item of [fit,smaller,larger,arrow,entry]) {
    item.addEventListener('mousedown',e=>{if (e instanceof MouseEvent && e.button===0) e.preventDefault()});
  }
  picker.append(fit,entry,arrow);
  track.append(smaller,rail,larger);
  tools.prepend(picker,track);
  entry.setAttribute('aria-haspopup','dialog');
  arrow.setAttribute('aria-haspopup','dialog');
  entry.addEventListener('click',()=>open(entry));
  entry.addEventListener('keydown',event=>{
    if(event.altKey && event.key==='ArrowDown'){event.preventDefault();open(entry)}
  });
  let update:(()=>void)|undefined;
  function open(owner:HTMLElement) {
    if (signal.aborted || !toolbar.isConnected) return;
    const panel=element('div','menu word-zoom-menu');
    const title=label(['显示比例','Zoom']);
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
    const list=element('div','word-zoom-presets');
    list.setAttribute('role','radiogroup');list.setAttribute('aria-label',title);
    const choices:[ZoomChoice,Caption][]=[
      [200,['200%','200%']],[100,['100%','100%']],[75,['75%','75%']],
      ['width',['页宽','Page width']],['text',['文字宽度','Text width']],['page',['整页','Whole page']],
    ];
    const radios=choices.map(([mode,name])=>{
      const control=button(label(name),()=>zoom.apply(mode));
      control.setAttribute('role','radio');
      return control;
    });
    list.addEventListener('keydown',event=>{
      const i=radios.findIndex(button=>button===event.target);
      if(i<0 || !['ArrowUp','ArrowRight','ArrowDown','ArrowLeft'].includes(event.key))return;
      event.preventDefault();
      const next=itemAt(radios, (i+(event.key==='ArrowUp'||event.key==='ArrowLeft'?-1:1)+radios.length)%radios.length);
      next.focus();next.click();
    });
    list.append(...radios);
    const custom=input(label(['百分比','Percent']),'','number');
    custom.min=slider.min;custom.max=slider.max;custom.step='1';custom.required=true;
    const accept=()=>{
      const valid=custom.checkValidity();
      custom.setAttribute('aria-invalid',String(!valid));
      if(valid)zoom.apply(custom.valueAsNumber);
    };
    custom.addEventListener('input',()=>custom.removeAttribute('aria-invalid'));
    custom.addEventListener('keydown',e=>{
      if (e.isComposing || e.key!=='Enter')return;
      e.preventDefault();accept();
    });
    custom.addEventListener('change',accept);
    panel.append(element('strong','',title),list,field(label(['百分比','Percent']),custom));
    const paint=()=>{
      const {mode,percent}=zoom.read();
      const selected=choices.findIndex(([m])=>m===(mode==='natural'?percent:mode));
      radios.forEach((radio,i)=>{
        radio.setAttribute('aria-checked',String(selected===i));
        radio.tabIndex=i===Math.max(0,selected)?0:-1;
      });
      custom.disabled=typeof mode==='string' && mode!=='natural';
      custom.removeAttribute('aria-invalid');
      custom.value=String(percent);
    };
    const close=app.popups.open(owner,panel,true,false,'bottom',()=>{
      owner.setAttribute('aria-expanded','false');
      signal.removeEventListener('abort',close);
      if(update===paint)update=undefined;
    });
    signal.addEventListener('abort',close,{once:true});
    owner.setAttribute('aria-expanded','true');
    update=paint;paint();
    radios.find(r=>r.tabIndex===0)?.focus({preventScroll:true});
  }
  return (percent:number)=>{position(percent);update?.()};
}

export function connectWordZoom(app: OfficeTools['app'], viewport: HTMLElement, paperStack: HTMLElement,
  toolbar: HTMLElement, signal: AbortSignal, setPaperMode: (mode: 'single' | 'spread') => void, controls: PageZoomControls) {
  const { tools, field, slider, smaller, larger, change, read, preview } = controls;
  const zoom: PageZoom = {
    read() { const { mode, scale } = read(); return { mode, percent: Math.round(scale * 100) } },
    preview,
    apply(next, layout) {
      if (layout) setPaperMode(layout);
      change(next);
      if (layout) viewport.scrollTop = 0;
    },
  };
  const sync = mountWordZoomStatus(app, tools, toolbar, field, slider, smaller, larger, zoom, signal);
  let paperX = 0, paperY = 0;
  function zoomAt(percent: number, point: { clientX: number; clientY: number }, target: EventTarget | null) {
    const page = (target instanceof Element ? target.closest<HTMLElement>('.office-page') : null)
      ?? viewport.querySelector<HTMLElement>('.office-page:not([hidden])');
    const before = page?.getBoundingClientRect();
    change(percent, { x: point.clientX, y: point.clientY });
    if (!before || !page || !before.width || !before.height) return;
    const after = page.getBoundingClientRect();
    const x = (point.clientX - before.left) / before.width;
    const y = (point.clientY - before.top) / before.height;
    viewport.scrollBy({ left: after.left + after.width * x - point.clientX,
      top: after.top + after.height * y - point.clientY });
    // Centered paper has no scroll range on that axis. Keep the pointer anchor
    // by shifting the paper by the part of the requested scroll that was clamped.
    const placed = page.getBoundingClientRect();
    const remainderX = point.clientX - placed.left - placed.width * x;
    const remainderY = point.clientY - placed.top - placed.height * y;
    if (Math.abs(remainderX) > .5 || Math.abs(remainderY) > .5) {
      paperX += remainderX;
      paperY += remainderY;
      paperStack.style.translate = paperX + 'px ' + paperY + 'px';
    }
  }
  viewport.addEventListener('wheel', event => {
    if (event.shiftKey && !event.ctrlKey && !event.deltaX && event.deltaY && viewport.scrollWidth > viewport.clientWidth) {
      event.preventDefault();
      const unit = event.deltaMode === WheelEvent.DOM_DELTA_LINE ? 16
        : event.deltaMode === WheelEvent.DOM_DELTA_PAGE ? viewport.clientWidth : 1;
      viewport.scrollLeft += event.deltaY * unit;
      return;
    }
    if (!event.ctrlKey || !event.deltaY) return;
    event.preventDefault();
    const delta = event.deltaMode === WheelEvent.DOM_DELTA_LINE ? event.deltaY * 16 : event.deltaY;
    zoomAt(read().scale * 100 * Math.exp(-Math.max(-160, Math.min(160, delta)) / 600), event, event.target);
  }, { signal, passive: false });
  let distance = 0;
  const pinch = (event: TouchEvent) => {
    if (event.touches.length !== 2) { distance = 0; return }
    const first = itemAt(event.touches, 0), second = itemAt(event.touches, 1);
    const next = Math.hypot(first.clientX - second.clientX, first.clientY - second.clientY);
    if (next < 4) return;
    event.preventDefault();
    const center = { clientX: (first.clientX + second.clientX) / 2, clientY: (first.clientY + second.clientY) / 2 };
    const target = viewport.ownerDocument.elementFromPoint(center.clientX, center.clientY);
    if (distance) zoomAt(read().scale * 100 * next / distance, center, target);
    distance = next;
  };
  viewport.addEventListener('touchstart', pinch, { signal, passive: false });
  viewport.addEventListener('touchmove', pinch, { signal, passive: false });
  for (const type of ['touchend', 'touchcancel'] as const) viewport.addEventListener(type, () => { distance = 0 }, { signal });
  return {
    sync,
    reset() {
      paperX = paperY = 0;
      paperStack.style.removeProperty('translate');
    },
  };
}
