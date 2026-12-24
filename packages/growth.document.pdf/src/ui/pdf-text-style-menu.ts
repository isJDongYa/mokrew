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
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

// Chinese typesetting names map to point sizes, including half-point values.
const chineseSizes:Readonly<Record<string,number>>={
  初号:42,小初:36,一号:26,小一:24,二号:22,小二:18,三号:16,小三:15,四号:14,小四:12,五号:10.5,小五:9,六号:7.5,小六:6.5,七号:5.5,八号:5,
};
export function parsePdfFontSize(value:string):string|undefined {
  const typed=value.normalize('NFKC').trim();
  const alias=chineseSizes[typed];
  if (typeof alias==='number') return String(alias);
  const match=/^(\d+(?:\.\d+)?|\.\d+)\s*(?:pt|磅)?$/iu.exec(typed);
  if (!match) return;
  const n=Number(match[1]);
  if (n>=1 && n<=300)return String(n);
  return undefined;
}
export function pdfNamedSizes():string[] {return Object.keys(chineseSizes)}
export function describePdfSize(value:string):string {
  const name=pdfNamedSizes().find(key=>String(chineseSizes[key])===value);
  return (name ? name+' · ' : '')+value+' pt';
}

export function openPdfTextStyleMenu(app:Workbench,anchor:HTMLElement,options:{label:string;current:string;choices:string[];
  size?:boolean;preserve?:()=>void;parse:(input:string)=>string|undefined;preview:(value:string|undefined,signal?:AbortSignal)=>Promise<void>;
  apply:(value:string)=>Promise<void>;invalid:string|((value:string)=>string)}) {
  const panel=element('div','menu pdf-text-style-menu');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',options.label);
  const query=input(options.label);
  query.setAttribute('role','combobox');
  query.setAttribute('aria-expanded','true');
  query.setAttribute('aria-autocomplete','list');
  query.autocomplete='off';
  const list=element('div','pdf-text-style-options');
  list.id='pdf-text-options-'+crypto.randomUUID();
  list.setAttribute('role','listbox');
  list.setAttribute('aria-label',options.label);
  query.setAttribute('aria-controls',list.id);
  const report=element('div','pdf-text-style-feedback muted');
  report.setAttribute('role','status');
  if(options.size && options.current) {
    const summary=app.language.startsWith('zh') ? describePdfSize(options.current) : options.current+' pt';
    query.placeholder=summary;
    panel.append(element('strong','pdf-text-current-size',summary));
  }
  panel.append(query,list,report);
  let shown:string[]=[];
  let active=-1;
  let timer=0;
  let request:AbortController|undefined;

  function preview(value?:string):void {
    clearTimeout(timer);
    request?.abort();
    request=undefined;
    void options.preview(undefined);
    if (!value || value===options.current) return;
    const controller=request=new AbortController();
    timer=window.setTimeout(()=>{
      void options.preview(value,controller.signal).catch((error: unknown) =>{
        if (!controller.signal.aborted) report.textContent=error instanceof Error ? error.message : String(error);
      });
    },110);
  }
  function choose(value:string|undefined):void {
    if (value===undefined) {
      if (options.size) {
        query.value=options.current;
        draw();
        query.select();
      }
      report.textContent=typeof options.invalid==='function'?options.invalid(query.value):options.invalid;
      return;
    }
    app.popups.close(true);
    if (value!==options.current) app.act(()=>options.apply(value));
  }
  function focused(next:number):void {
    active=next;
    for (const [index,row] of Array.from(list.children).entries()) row.toggleAttribute('data-active',index===active);
    const option=list.children[active];
    if (option) {
      query.setAttribute('aria-activedescendant',option.id);
      option.scrollIntoView({block:'nearest'});
    } else query.removeAttribute('aria-activedescendant');
    report.textContent='';
    preview(shown[active] && options.parse(itemAt(shown, active)));
  }
  function draw():void {
    active=-1;
    query.removeAttribute('aria-activedescendant');
    report.textContent='';
    shown=options.choices.filter(value=>value.toLocaleLowerCase().includes(query.value.trim().toLocaleLowerCase()));
    list.replaceChildren(...shown.map((value,index)=>{
      const points=options.parse(value);
      const alias=options.size && points && points!==value;
      const row=button(alias ? describePdfSize(points) : value,()=>choose(points));
      row.id=list.id+'-'+index;
      row.tabIndex=-1;
      row.setAttribute('role','option');
      const selected=points===options.current && !(alias && options.choices.includes(points));
      row.setAttribute('aria-selected',String(selected));
      if(selected) row.prepend(icon('check'));
      row.addEventListener('pointerdown',event=>event.preventDefault());
      row.addEventListener('pointerenter',()=>focused(index));
      return row;
    }));
    preview();
  }
  query.addEventListener('input',draw);
  query.addEventListener('keydown',event=>{
    if (event.isComposing) return;
    if (event.key==='ArrowUp' || event.key==='ArrowDown') {
      if (!shown.length) return;
      event.preventDefault();
      const next=active<0 ? event.key==='ArrowDown' ? 0 : shown.length-1
        : (active+(event.key==='ArrowDown'?1:-1)+shown.length)%shown.length;
      focused(next);
    } else if (event.key==='Enter') {
      event.preventDefault();
      choose(options.parse(shown[active] ?? query.value));
    }
  });
  list.addEventListener('pointerleave',()=>focused(-1));
  draw();
  anchor.setAttribute('aria-expanded','true');
  app.popups.open(anchor,panel,true,false,'bottom',()=>{
    preview();
    anchor.setAttribute('aria-expanded','false');
    options.preserve?.();
  });
}
