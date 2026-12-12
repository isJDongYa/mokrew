import { button, element, icon, input } from './dom.js';
import type { Workbench } from './web.js';

export function openPdfTextStyleMenu(app:Workbench,anchor:HTMLElement,options:{label:string;current:string;choices:string[];
  preserve?:()=>void;parse:(input:string)=>string|undefined;preview:(value:string|undefined,signal?:AbortSignal)=>Promise<void>;
  apply:(value:string)=>Promise<void>;invalid:string}) {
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
      void options.preview(value,controller.signal).catch(error=>{
        if (!controller.signal.aborted) report.textContent=error instanceof Error ? error.message : String(error);
      });
    },110);
  }
  function choose(value:string|undefined):void {
    if (value===undefined) { report.textContent=options.invalid; return }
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
    preview(shown[active]);
  }
  function draw():void {
    active=-1;
    query.removeAttribute('aria-activedescendant');
    report.textContent='';
    shown=options.choices.filter(value=>value.toLocaleLowerCase().includes(query.value.trim().toLocaleLowerCase()));
    list.replaceChildren(...shown.map((value,index)=>{
      const row=button(value,()=>choose(value));
      row.id=list.id+'-'+index;
      row.tabIndex=-1;
      row.setAttribute('role','option');
      row.setAttribute('aria-selected',String(value===options.current));
      if(value===options.current) row.prepend(icon('check'));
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
      choose(shown[active] ?? options.parse(query.value));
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
