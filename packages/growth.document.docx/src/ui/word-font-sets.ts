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
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { officeFontAvailable, officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';

const groups:readonly [Caption,string[]][]=[
  [['公文','Formal'],['仿宋','FangSong','STFangsong','Songti SC','宋体','SimSun','Noto Serif CJK SC','Times New Roman','Georgia']],
  [['演讲','Presentations'],['PingFang SC','Hiragino Sans GB','微软雅黑','Microsoft YaHei','Noto Sans CJK SC','Helvetica Neue','Arial','Verdana']],
  [['创意','Display'],['Kaiti SC','楷体','KaiTi','STKaiti','Baskerville','Chalkboard','Didot','Optima','Palatino','Courier New']],
];

export function wordFontSets(tools:OfficeTools,list:HTMLElement,query:HTMLInputElement,
  current:string,sample:string,typography:OfficeTypography|undefined,choose:(name:string)=>void,preview:(name?:string)=>void) {
  const title=tools.label(['字体集','Font collections']);
  const panel=element('section','word-font-sets');
  panel.setAttribute('aria-label',title);
  panel.id=list.id+'-sets';
  panel.hidden=true;
  const tip=element('div','word-font-sets-tip');
  const key=tools.app.storage(':word-font-sets-tip');
  try{tip.hidden=localStorage.getItem(key)==='seen'}catch{ /* Optional preference. */ }
  const dismiss=()=>{
    tip.hidden=true;
    try{localStorage.setItem(key,'seen')}catch{ /* The list still works without storage. */ }
  };
  const leave=(returnFocus=true)=>{
    if(panel.hidden)return;
    panel.hidden=true;
    list.hidden=false;
    trigger.setAttribute('aria-expanded','false');
    preview();
    if(returnFocus)trigger.focus({preventScroll:true});
  };
  const back=button(tools.label(['返回字体列表','Back to font list']),()=>leave());
  panel.append(back);
  const build=()=>{
    const available=typography?.availability??new Map<string,boolean>();
    const text=sample||'观测站 Aa 123';
    for(const [label,names] of groups){
      const installed=names.filter(name=>officeFontAvailable(name,available));
      if(!installed.length)continue;
      const group=element('fieldset');
      group.append(element('legend','',tools.label(label)));
      for(const name of installed){
        const row=button(name,()=>choose(name));
        const face=element('span','',text);
        face.style.fontFamily=officeFontFamily(name,typography);
        row.replaceChildren(element('small','',name),face);
        row.setAttribute('aria-pressed',String(name.toLowerCase()===current.toLowerCase()));
        row.addEventListener('pointerenter',()=>preview(name));
        row.addEventListener('focus',()=>preview(name));
        row.addEventListener('pointerleave',()=>preview());
        row.addEventListener('blur',()=>preview());
        group.append(row);
      }
      panel.append(group);
    }
    if(panel.childElementCount===1)panel.append(element('p','',tools.label([
      '没有找到此集合中的本机字体。','No fonts in these collections are installed.',
    ])));
  };
  const show=()=>{
    dismiss();
    if(panel.childElementCount===1)build();
    panel.hidden=false;
    list.hidden=true;
    trigger.setAttribute('aria-expanded','true');
    const active=panel.querySelector<HTMLButtonElement>('[aria-pressed=true]')??back;
    active.focus({preventScroll:true});
    active.scrollIntoView({block:'nearest'});
  };
  const trigger=button(title,()=>panel.hidden?show():leave());
  trigger.setAttribute('aria-expanded','false');
  trigger.setAttribute('aria-controls',panel.id);
  const hide=button(tools.label(['我知道了','Got it']),()=>{dismiss();query.focus({preventScroll:true})});
  const open=button(tools.label(['立即展开','Browse now']),show);
  tip.append(element('span','',tools.label(['在字体集中预览本机的公文、演讲与创意字体。','Preview installed fonts by use.'])),hide,open);
  panel.addEventListener('keydown',event=>{
    if(event.key==='ArrowLeft'){event.preventDefault();leave()}
  });
  query.addEventListener('focus',()=>leave(false));
  return {trigger,tip,panel};
}
