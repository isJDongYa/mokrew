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
import { button, element } from '@mokrew/workbench/ui/elements';
import { object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {discoverWordFonts,wordPointSizes,wordSizeValue} from './word-font-combo.js';
import {fontSearchKeys} from './word-font-search.js';
import {standardColors,themeColors} from './word-color-picker.js';
import { officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';

type Ink = {color?:string;themeColor?:string;underlineColor?:string};
const points=[5,5.5,6,6.5,7,7.5,8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,36,48,56,72];
const familyKeys=['eastAsiaFont','asciiFont','complexScriptFont'];
const sizeKeys=['fontSize','complexScriptFontSize'];

// The popup remains inside its modal dialog. Picking an option only updates
// the same draft as typing into the underlying field.
export function attachWordFontFields(dialog:HTMLDialogElement,tools:OfficeTools,word:Fields,
  typography:OfficeTypography|undefined,ink:Ink) {
  const page=dialog.querySelector<HTMLElement>('.word-settings-page');
  if(!page)return;
  const field=(key:string)=>page.querySelector<HTMLInputElement>('input[name="'+key+'"]');
  const label=tools.label.bind(tools);
  const box=element('div','word-font-field-popup');
  box.popover='manual';
  box.id='word-font-options-'+crypto.randomUUID();
  box.setAttribute('role','listbox');
  dialog.append(box);
  let current:HTMLInputElement|undefined;
  let choices:HTMLButtonElement[]=[];
  let active=-1;
  let filter='';
  const local:string[]=[];
  let picking=false;
  const finished=()=>{
    if(!current)return;
    current.setAttribute('aria-expanded','false');
    current.removeAttribute('aria-activedescendant');
    current.parentElement?.querySelector('button')?.setAttribute('aria-expanded','false');
    current=undefined;
    box.replaceChildren();
    choices=[];
  };
  const close=()=>{
    if(box.matches(':popover-open'))box.hidePopover();
    finished();
  };
  box.addEventListener('beforetoggle',e=>{if((e).newState==='closed')finished()});
  const point=(index:number)=>{
    active=index;
    for(const [i,b] of choices.entries())b.toggleAttribute('data-active',i===active);
    if(current && choices[index]){
      current.setAttribute('aria-activedescendant',choices[index].id);
      choices[index].scrollIntoView({block:'nearest'});
    }else current?.removeAttribute('aria-activedescendant');
  };
  const position=()=>{
    if(!current)return;
    const r=(current.parentElement ?? current).getBoundingClientRect();
    const w=Math.min(innerWidth-20,Math.max(r.width,current.type==='color'?248:current.name.endsWith('Size')?160:248));
    const up=innerHeight-r.bottom<210&&r.top>innerHeight-r.bottom;
    Object.assign(box.style,{width:w+'px',left:Math.max(6,Math.min(r.left,innerWidth-w-8))+'px',
      top:up?'auto':r.bottom+3+'px',bottom:up?innerHeight-r.top+3+'px':'auto',
      maxHeight:Math.max(56,Math.min(268,(up?r.top:innerHeight-r.bottom)-12))+'px'});
  };
  function render(){
    const input=current;
    if(!input)return;
    const {name}=input;
    const query=filter.trim().toLowerCase();
    const isColor=input.type==='color';
    box.dataset.fontField=name;
    box.replaceChildren();
    choices=[];
    let initial=-1;
    const add=(value:string,caption:string,selected:boolean,display?:string,theme?:string)=>{
      const item=button(caption,()=>{
        close();
        if(isColor){
          if(name==='color'){
            ink.color=value;
            if(theme!==undefined)ink.themeColor=theme;
        else delete ink.themeColor;
          }else ink.underlineColor=value;
        }
        input.value=display??value;
        picking=true;
        try {input.dispatchEvent(new Event('change',{bubbles:true}))} finally {picking=false}
        input.focus({preventScroll:true});
      });
      item.tabIndex=-1;
      item.setAttribute('role','option');
      item.setAttribute('aria-selected',String(selected));
      item.id=box.id+'-'+choices.length;
      item.dataset.value=value;
      if(theme)item.dataset.theme=theme;
      if(selected&&initial<0)initial=choices.length;
      choices.push(item);
      box.append(item);
      return item;
    };
    if(isColor){
      const font=name==='color';
      const token=font?ink.themeColor:undefined;
      const chosen=(font?ink.color:ink.underlineColor)??input.value;
      add('auto',label(['自动','Automatic']),chosen==='auto',font?'#202126':'#000000');
      const swatch=(rgb:string,title:string,theme?:string)=>{
        const b=add(rgb,title,theme?theme===token:!token&&chosen.toUpperCase()===rgb.toUpperCase(),rgb,theme);
        b.style.setProperty('--swatch',rgb);
        b.title=title;
      };
      const palette=object(object(word.themePalette).palette);
      if(Object.keys(palette).length)box.append(element('strong','',label(['主题颜色','Theme colors'])));
      for(const [key,theme,title] of themeColors){
        const color=solidColor(palette[key]);
        if(color)swatch(color,label(title),font?theme:undefined);
      }
      box.append(element('strong','',label(['标准色','Standard colors'])));
      for(const color of standardColors)swatch(color,color);
    }else if(sizeKeys.includes(name)){
      const currentSize=wordSizeValue(input.value);
      if(tools.app.language.startsWith('zh'))for(const [key,value] of wordPointSizes){
        if(!query||key.includes(query))add(key,key+'  ·  '+value+' 磅',input.value===key);
      }
      for(const value of points){
        if(!query||String(value).startsWith(query))add(String(value),String(value),!wordPointSizes.has(input.value)&&currentSize===value);
      }
    }else{
      const families=[...new Set([input.value,...(typography?.used??[]),...records(word.fonts).map(f=>stringValue(f.name)),
        'Arial','Times New Roman','Arial Unicode MS','宋体','微软雅黑','苹方-简',...local])];
      for(const f of families){
        if(!f||(query&&!fontSearchKeys(f).some(k=>k.includes(query))))continue;
        const option=add(f,f,input.value===f);
        option.style.fontFamily=officeFontFamily(f,typography);
      }
    }
    if(!choices.length)box.append(element('small','',label(['没有匹配项','No matches'])));
    position();
    point(initial>=0?initial:choices.length?0:-1);
  }
  const show=(input:HTMLInputElement)=>{
    if(input.disabled)return;
    if(current===input){close();input.focus();return}
    close();
    current=input;filter='';
    input.focus({preventScroll:true});
    input.setAttribute('aria-expanded','true');
    input.parentElement?.querySelector('button')?.setAttribute('aria-expanded','true');
    box.setAttribute('aria-label',input.ariaLabel??'');
    box.showPopover();
    render();
    if(familyKeys.includes(input.name)&&!local.length)void discoverWordFonts().then(items=>{
      local.push(...items);
      if(current===input&&input.isConnected)render();
    });
  };
  for(const key of [...familyKeys,...sizeKeys,'color','underlineColor']){
    const input=field(key),wrapper=element('span','word-font-field');
    if(!input)continue;
    wrapper.dataset.auto=label(['自动','Automatic']);
    const trigger=button('⌄',()=>show(input));
    trigger.setAttribute('aria-label',label(['选择','Choose '])+input.ariaLabel);
    for(const el of [trigger,input]){
      el.setAttribute('aria-haspopup','listbox');
      el.setAttribute('aria-controls',box.id);
      el.setAttribute('aria-expanded','false');
    }
    input.replaceWith(wrapper);
    wrapper.append(input,trigger);
    // Do not close an open list before the toggle's click handler can run.
    trigger.addEventListener('pointerdown',e=>e.preventDefault());
    const sync=()=>{trigger.disabled=input.disabled};
    sync();
    const watch=new MutationObserver(sync);
    watch.observe(input,{attributes:true,attributeFilter:['disabled']});
    dialog.addEventListener('close',()=>watch.disconnect(),{once:true});
    const onInput=()=>{
      if(picking)return;
      if(input.type==='color'){
        if(key==='color'){ink.color=input.value;delete ink.themeColor}
        else ink.underlineColor=input.value;
      }else if(current===input){filter=input.value;render()}
    };
    input.addEventListener('input',onInput,true);
    if(input.type==='color')input.addEventListener('change',onInput,true);
    input.addEventListener('keydown',e=>{
      if(e.isComposing)return;
      if(current!==input){
        if(e.key!=='ArrowDown')return;
        e.preventDefault();show(input);return;
      }
      if(e.key==='Tab'){close();return}
      if(!['ArrowUp','ArrowDown','Enter','Escape','Home','End'].includes(e.key))return;
      e.preventDefault();e.stopPropagation();
      if(e.key==='Escape')close();
      else if(e.key==='Enter')choices[active]?.click();
      else point(e.key==='Home'?0:e.key==='End'?choices.length-1:
        Math.min(choices.length-1,Math.max(0,active+(e.key==='ArrowDown'?1:-1))));
    });
  }
  dialog.addEventListener('close',close,{once:true});
  dialog.addEventListener('cancel',event=>{
    if(current){event.preventDefault();close()}
  });
  dialog.addEventListener('scroll',close);
  dialog.addEventListener('pointerdown',e=>{
    const target=e.target;
    if(current&&target instanceof Node&&!box.contains(target)&&!current.parentElement?.contains(target))close();
  });
}
