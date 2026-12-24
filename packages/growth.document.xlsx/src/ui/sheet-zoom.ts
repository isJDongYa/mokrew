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

export const worksheetZoomBounds={min:10,max:400};
// The automatic command stops below the manual limit. Confirmed with single
// cells, short ranges and a distant selection in two workbench window heights.
export const automaticZoomLimit=333;
const presets=[200,100,75,50,25];
type Label=(zh:string,en:string)=>string;

// Keep the draft local to the dialog. Merely visiting a preset must never
// change the visible grid or the sheet's stored scale.
export function openSheetZoom(label:Label,value:number,apply:(value:number,fit:boolean)=>void,signal:AbortSignal){
  const title=label('显示比例','Zoom');
  const cancel=label('取消','Cancel'),accept=label('确定','OK');
  const close=label('关闭','Close');
  const dialog=element('dialog','sheet-zoom-dialog');
  dialog.setAttribute('aria-label',title);
  function titleBar(heading:string,exit:()=>void){
    const bar=element('header','sheet-zoom-header',heading);
    const dismiss=button(close,exit,undefined,'sheet-zoom-close');
    dismiss.textContent='';
    bar.append(dismiss);
    return bar;
  }
  const main=element('form');
  const textbox=input(label('自定义比例','Custom percentage'),String(value));
  textbox.inputMode='numeric';
  textbox.autocomplete='off';
  textbox.maxLength=8;
  const options=element('fieldset');
  options.append(element('legend','',label('缩放','Magnification')));
  const radio=(name:string,display:string)=>{
    const option=element('label');
    const choice=input(display,name,'radio');
    choice.name='zoomPercent';
    option.append(choice,display);
    options.append(option);
    return choice;
  };
  const buttons=presets.map(n=>radio(String(n),n+'%'));
  const toSelection=radio('fit',label('恰好容纳选定区域(F)','Fit selection (F)'));
  const custom=radio('custom',label('自定义(C)','Custom (C)'));
  const line=element('div','sheet-zoom-custom');
  line.append(custom.closest('label')??custom,textbox,element('span','','%'));
  options.append(line);
  const selectText=()=>{custom.checked=true;textbox.focus();textbox.select()};
  const initial=buttons.find(option=>Number(option.value)===value)??custom;
  initial.checked=true;
  for(const option of [...buttons,toSelection]){
    // Fit keeps the custom field at its manual upper bound in the External
    // dialog. Its value is never the result of fitting the viewport.
    option.onchange=()=>{
      if(option.checked)textbox.value=option===toSelection?String(worksheetZoomBounds.max):option.value;
    };
  }
  custom.onchange=selectText;
  textbox.onfocus=()=>{custom.checked=true};
  textbox.oninput=()=>{custom.checked=true};
  const warning=element('dialog','sheet-zoom-dialog sheet-zoom-warning');
  warning.setAttribute('role','alertdialog');
  const message=label('数字必须在 10 与 400 之间。请再次输入属于上述区域的数字。',
    'Enter a number between 10 and 400.');
  warning.setAttribute('aria-label',message);
  const acknowledge=()=>{warning.close();selectText()};
  const confirm=button(accept,acknowledge,undefined,'sheet-zoom-primary');
  const alertActions=element('footer');
  alertActions.append(confirm);
  warning.append(titleBar('',acknowledge),element('p','',message),alertActions);
  warning.oncancel=e=>{e.preventDefault();acknowledge()};
  const finish=()=>{
    if(warning.open)warning.close();
    warning.remove();
    if(dialog.open)dialog.close();
    dialog.remove();
    signal.removeEventListener('abort',finish);
  };
  const submit=()=>{
    const raw=textbox.value.trim();
    const number=Number(raw);
    if(!/^\d+$/u.test(raw)||number<worksheetZoomBounds.min||number>worksheetZoomBounds.max){
      warning.showModal();confirm.focus();
      return;
    }
    finish();
    if(!signal.aborted)apply(number,toSelection.checked);
  };
  const actions=element('footer');
  actions.append(button(cancel,finish),button(accept,submit,undefined,'sheet-zoom-primary'));
  main.append(options,actions);
  main.onsubmit=e=>{e.preventDefault();submit()};
  dialog.append(titleBar(title,finish),main);
  dialog.oncancel=e=>{e.preventDefault();finish()};
  dialog.onkeydown=e=>{
    if(e.isComposing||warning.open)return;
    if(e.key==='Enter'&&!(e.target instanceof HTMLButtonElement)){e.preventDefault();submit()}
    if(e.altKey&&e.code==='KeyF'){e.preventDefault();toSelection.click();toSelection.focus()}
    if(e.altKey&&e.code==='KeyC'){e.preventDefault();selectText()}
    e.stopPropagation();
  };
  warning.onkeydown=e=>e.stopPropagation();
  signal.addEventListener('abort',finish,{once:true});
  document.body.append(dialog,warning);
  dialog.showModal();
  if(initial===custom)selectText();
  else initial.focus();
}

// The grid is zoomed with its contents, but the scrollbar belongs to the
// window. Keep it at the screen size defined by the workbench theme.
export function setupWorksheetZoomScrollbar(scroller:HTMLElement,density=1){
  if(!CSS.supports('selector(::-webkit-scrollbar)')||matchMedia('(forced-colors: active)').matches)return;
  scroller.style.setProperty('--worksheet-control-zoom','calc(var(--sheet-axis-zoom, 1) * '+density+')');
}

export function worksheetFitScale(scroller:HTMLElement,box:DOMRect,width:number,height:number,headingPadding=0,
  projected?:{rows:(scale:number)=>number;columns?:(scale:number)=>number;heading:number;margin:number}){
  const scrollbarWidth=scroller.offsetWidth-scroller.clientWidth;
  const scrollbarHeight=scroller.offsetHeight-scroller.clientHeight;
  const fixed=scroller.style.getPropertyValue('--worksheet-control-zoom')?
    parseFloat(getComputedStyle(scroller).getPropertyValue('--worksheet-scroll-size')):0;
  // Overlay scrollbars reserve no space. For native or split-pane controls
  // retain the measured scrollbar in the grid's coordinate system.
  function ratio(available:number,content:number,scrollbar:number){
    return fixed&&scrollbar?(available-fixed)/Math.max(1,content):available/Math.max(1,content+scrollbar);
  }
  if(projected){
    // Fixed-pixel controls cannot be scaled with the row content. Reserve
    // the visible half of the fill handle beyond the final cell.
    const {rows,columns,heading,margin}=projected;
    let lo=worksheetZoomBounds.min,hi=automaticZoomLimit;
    while(hi>lo){
      const mid=Math.ceil((lo+hi)/2),zoom=mid/100;
      const reserved=(size:number)=>size?(fixed||size*zoom):0;
      const occupied=rows(zoom)+(heading-headingPadding)*zoom+headingPadding+margin+reserved(scrollbarHeight);
      const across=(columns?columns(zoom):width*zoom)+margin+reserved(scrollbarWidth);
      if(occupied<=box.height && across<=box.width)lo=mid;
      else hi=mid-1;
    }
    return lo;
  }
  // Fit against the nominal heading, reserving its full on-screen margins
  // even below 100%. The previous zoom must not influence a second fit.
  const scale=Math.min(ratio(box.width,width,scrollbarWidth),ratio(box.height,height,scrollbarHeight),
    ratio(box.height-headingPadding,height-headingPadding,scrollbarHeight));
  return Math.max(worksheetZoomBounds.min,Math.min(automaticZoomLimit,Math.floor(100*scale)));
}
