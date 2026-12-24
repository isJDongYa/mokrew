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
import type { PdfEdit } from './pdf-edit.js';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function showPdfTextBlockLayout(tools:OfficeTools<PdfEdit>, target:Fields, initial:{text:string;width:number;height:number;fontSize:number;spacing?:number},
  signal:AbortSignal, inspect:(command:Fields,signal:AbortSignal)=>Promise<{plan:Fields;revision:number}>, apply:(command:Fields,revision:number)=>Promise<void>):void {
  if (signal.aborted || document.querySelector('.pdf-text-block-layout[open]')) return;
  const label = tools.label.bind(tools);
  const dialog=element('dialog','pdf-scan-preview pdf-text-block-layout');
  const title=label(['原生文字块排版','Native text block layout']);
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(label(['关闭','Close']),()=>dialog.close(),'x'));
  const form=element('form','pdf-text-block-controls');
  const fields=element('div','pdf-text-block-fields');
  const editor=element('textarea');
  editor.value=initial.text; editor.rows=3; editor.maxLength=4000;
  const measureField=(caption:readonly[string,string],value:number)=>{
    const fieldName=label(caption);
    const control=input(fieldName,String(Math.round(value*10)/10),'number');
    control.step='any';
    fields.append(field(fieldName,control));
    return control;
  };
  const width=measureField(['块宽度（pt）','Block width (pt)'],initial.width);
  const height=measureField(['块高度（pt）','Block height (pt)'],initial.height);
  const lineHeight=measureField(['基线行距（pt）','Baseline spacing (pt)'],initial.fontSize*1.25);
  const spacing=measureField(['字距（pt）','Character spacing (pt)'],initial.spacing??0);
  const indent=measureField(['首行缩进（pt）','First-line indent (pt)'],0);
  const alignLabel=label(['段落对齐','Paragraph alignment']);
  const align=element('select');
  align.append(new Option(label(['左对齐','Left align']),'left'),new Option(label(['居中','Center']),'center'),
    new Option(label(['右对齐','Right align']),'right'),new Option(label(['两端对齐','Justify']),'justify'));
  fields.append(field(alignLabel,align));
  const shortcuts=element('div','pdf-paragraph-align');
  shortcuts.setAttribute('role','group');
  shortcuts.setAttribute('aria-label',alignLabel);
  const alignments=['align-left','align-center','align-right','align-justify'];
  const alignButtons=Array.from(align.options,(option,index)=>button(option.textContent??'',()=>{
    align.value=option.value;
    align.dispatchEvent(new Event('change',{bubbles:true}));
  },alignments[index]));
  shortcuts.append(...alignButtons);
  fields.append(shortcuts);
  function refreshAlignment(){
    alignButtons.forEach((b,i)=>b.setAttribute('aria-pressed',String(i===align.selectedIndex)));
  }
  refreshAlignment();
  align.addEventListener('change',refreshAlignment);
  const hanging=measureField(['悬挂缩进（pt）','Hanging indent (pt)'],0);
  const before=measureField(['段前（pt）','Space before (pt)'],0);
  const after=measureField(['段后（pt）','Space after (pt)'],0);
  const selected=measureField(['设置第几段','Paragraph number'],1);
  selected.step='1';selected.min='1';
  const labelField=selected.closest('label')??selected.parentElement;
  const controls=[lineHeight,indent,hanging,before,after,align];
  const settings=()=>({lineHeight:Number(lineHeight.value),indent:Number(indent.value),hanging:Number(hanging.value),
    before:Number(before.value),after:Number(after.value),align:align.value});
  const choices=new Map<number,ReturnType<typeof settings>>();
  const defaults=settings();
  let editing=1;
  const count=()=>editor.value.split('\n').length;
  function displayParagraph(n:number) {
    editing=n;selected.value=String(n);
    const row=choices.get(n)??defaults;
    lineHeight.value=String(row.lineHeight);indent.value=String(row.indent);hanging.value=String(row.hanging);
    before.value=String(row.before);after.value=String(row.after);align.value=row.align;
    refreshAlignment();
  }
  const sync=()=>{
    const total=count();
    selected.max=String(total);
    if(labelField)labelField.hidden=total<2;
    for(const k of choices.keys())if(k>total)choices.delete(k);
    if(editing>total)displayParagraph(total);
  };
  sync();
  editor.addEventListener('input',sync);
  for(const ctrl of controls)for(const name of ['input','change'])ctrl.addEventListener(name,()=>choices.set(editing,settings()));
  selected.addEventListener('change',()=>{
    const next=Number(selected.value);
    displayParagraph(Number.isInteger(next)&&next>=1&&next<=count()?next:editing);
  });
  const preview=textButton(label(['预览文字范围','Preview text bounds']),()=>form.requestSubmit(),'eye');
  fields.append(preview);
  form.append(field(label(['内容','Text content']),editor),fields);
  const scroll=element('div','pdf-text-block-overview');
  const bounds=element('div','pdf-text-block-boundary');
  bounds.setAttribute('aria-label',label(['文字块边界','Text block boundary']));
  scroll.append(bounds);
  const status=element('p','muted');
  status.setAttribute('role','status');
  const footer=element('footer','pdf-clean-copy-footer');
  const lifetime=new AbortController();
  let running:AbortController|undefined;
  let proposed:{command:Fields;revision:number}|undefined;
  const commit=textButton(label(['应用排版','Apply text layout']),()=>tools.app.act(async()=>{
    if (!proposed || commit.disabled) return;
    const current=proposed;
    commit.disabled=true;
    try { await apply(current.command,current.revision); dialog.close(); }
    catch(error) { status.textContent=error instanceof Error ? error.message : String(error); }
  }), 'check','primary-button');
  commit.disabled=true;
  footer.append(status,commit);
  let scheduled=0;
  function clear() {
    clearTimeout(scheduled);
    running?.abort();
    proposed=undefined;
    commit.disabled=true;
    bounds.replaceChildren();
    status.textContent='';
  }
  for(const event of ['input','change']) form.addEventListener(event,()=>{
    clear();
    scheduled=window.setTimeout(()=>{ if(dialog.open)form.requestSubmit() },175);
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    clear();
    if (!editor.value.trim()) return;
    const controller=new AbortController();
    running=controller;
    const cancel=AbortSignal.any([signal,lifetime.signal,controller.signal]);
    choices.set(editing,settings());
    const paragraphs=Array.from({length:count()},(_,n)=>choices.get(n+1)??defaults);
    const values={text:editor.value,width:Number(width.value),height:Number(height.value),spacing:Number(spacing.value),...itemAt(paragraphs, 0),paragraphs};
    const command={...target,operation:'reflowTextBlock',layout:values};
    status.textContent=label(['正在测量原生字体…','Measuring the native font…']);
    tools.app.act(async()=>{
      try {
        const {plan,revision}=await inspect(command,cancel);
        if(cancel.aborted || controller!==running) return;
        const scale=Math.min(2,520/Math.max(numeric(plan.usedWidth),values.width),260/Math.max(numeric(plan.usedHeight),values.height));
        bounds.style.width=values.width*scale+'px';
        bounds.style.height=values.height*scale+'px';
        const fontSize=numeric(plan.fontSize)*scale;
        const unfitted=records(plan.unfitted);
        const rejected=new Set(unfitted.map(line=>numeric(line.line)));
        for(const [index,line] of records(plan.lines).entries()) {
          const show=element('span','pdf-text-block-line',stringValue(line.text));
          show.style.left=numeric(line.x)*scale+'px';
          show.style.top=-numeric(line.y)*scale+'px';
          show.style.width=numeric(line.width)*scale+'px';
          show.style.letterSpacing=values.spacing*scale+'px';
          show.dataset.lineX=String(line.x);
          show.dataset.lineY=String(line.y);
          show.dataset.lineWidth=String(line.width);
          show.dataset.paragraph=String(line.paragraph);
          if(paragraphs[numeric(line.paragraph)]?.align==='justify' && !line.final)show.style.textAlignLast='justify';
          show.style.fontSize=fontSize+'px';
          show.classList.toggle('pdf-text-block-overflow',rejected.has(index));
          show.dataset.start=String(line.start);
          show.dataset.end=String(line.end);
          bounds.append(show);
        }
        const overflow=plan.overflow===true;
        bounds.toggleAttribute('data-overflow',overflow);
        status.textContent=overflow ? label(['文字超出边界，请调整范围或缩短文字','Text exceeds the boundary. Adjust the area or shorten the text.'])
          : label(['文字位于指定边界内','The text fits inside the selected boundary']);
        if(overflow&&unfitted.length){
          status.textContent+=' · '+label(['首个未容纳行范围','First line outside the boundary'])+
            ' ['+numeric(itemAt(unfitted, 0).start)+', '+numeric(itemAt(unfitted, 0).end)+')';
        }
        if(!overflow) { proposed={command,revision}; commit.disabled=false; }
      } catch(error) {
        if(!cancel.aborted) status.textContent=error instanceof Error ? error.message : String(error);
      }
    });
  });
  const close=()=>{ clear();lifetime.abort(); signal.removeEventListener('abort',close); dialog.remove(); };
  dialog.addEventListener('close',close,{once:true});
  signal.addEventListener('abort',close,{once:true});
  dialog.append(header,form,scroll,footer);
  document.body.append(dialog);
  dialog.showModal();
  editor.focus();
}
