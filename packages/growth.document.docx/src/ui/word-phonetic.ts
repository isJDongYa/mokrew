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
import type { WordTools } from './word-tools.js';
import { element } from '@mokrew/workbench/ui/elements';
import { changes } from './word-settings.js';
import { optionalField, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeField } from '@mokrew/document/ui/office-ribbon';
import { isWordTextEditable } from './word-format-controls.js';

export function alignRuby(node:HTMLElement,alignment:string){
  const right=alignment==='right'||alignment==='rightVertical';
  // CSS ruby-align has a logical start but no logical end. Keep each
  // fragment in its authored direction while aligning the track from the right.
  node.style.setProperty('ruby-align',alignment==='left'||right?'start'
    :alignment==='distributeSpace'?'space-around':alignment==='distributeLetter'?'space-between':'center');
  if(right)node.dir='rtl';
  else node.removeAttribute('dir');
}

export function phoneticGuideTool(tools:WordTools,paragraphId:string,runs:Fields[],text:string,
  start:number,end:number,baseSize:number,enabled:boolean){
  let offset=0,existing:Fields|undefined;
  for(const run of runs){
    const next=offset+stringValue(run.text).length;
    if(start<next&&offset<end&&run.ruby){
      if(offset===start&&next===end)existing=object(run.ruby);
      else enabled=false;
    }
    offset=next;
  }
  const base=text.slice(start,end);
  const editable=enabled && paragraphId && /\p{Script=Han}/u.test(base) && !/[\r\n\t]/u.test(base)
    && isWordTextEditable(runs.filter(r=>!r.ruby)) && base.length<=512;
  const current=records(existing?.annotationRuns).map(run=>stringValue(run.text)).join('');
  const fields:OfficeField[]=[
    {id:'guide',label:['读音','Reading'],value:current},
    {id:'language',label:['标注语言','Guide language'],value:stringValue(existing?.language)||'zh-CN'},
    {id:'fontSize',label:['读音字号（pt）','Guide size (pt)'],type:'number',value:String(numeric(existing?.fontSize)||8)},
    {id:'alignment',label:['注音对齐','Alignment'],value:stringValue(existing?.alignment)||'center',options:[
      ['center',['居中','Center']],['left',['靠左','Left']],['right',['靠右','Right']],
      ['distributeSpace',['分散对齐','Distribute spaces']],['distributeLetter',['两端对齐','Distribute letters']],
      ...(existing?.alignment==='rightVertical'?[['rightVertical',['竖排靠右','Right vertical']] as const]:[]),
    ]},
  ];
  const characters=Array.from(base);
  if(!existing && characters.length>1 && /^\p{Script=Han}+$/u.test(base))
    fields.push({id:'units',label:['注音方式','Reading units'],value:'word',options:[
      ['word',['整组','Together']],['characters',['逐字（读音用空格分隔）','Per character (space-separated)']],
    ]});
  if(existing)fields.push({id:'action',label:['操作','Action'],value:'edit',
    options:[['edit',['编辑注音','Edit reading']],['remove',['删除注音','Remove reading']]]});
  const command={kind:'word.setPhoneticGuide' as const,paragraphId,startOffset:start,endOffset:end};
  const readings=(units:string|undefined,guide:string)=>{
    if(units!=='characters')return [{text:base,guide,startOffset:start,endOffset:end}];
    const values=guide.split(/\s+/u);
    let at=start;
    return characters.map((text,i)=>{
      const startOffset=at;
      at+=text.length;
      return {text,guide:values[i]??'',startOffset,endOffset:at};
    });
  };
  return tools.form(['拼音指南','Phonetic guide'],'languages',fields,editable?values=>{
    if(values.action==='remove')return {...command,remove:true};
    const rows=readings(values.units,values.guide?.trim()||'');
    return changes(rows.map(({guide,startOffset,endOffset})=>({...command,startOffset,endOffset,guide,
      ...optionalField('language',values.language),...optionalField('alignment',values.alignment),fontSize:Number(values.fontSize),
      ...(!existing?{baseFontSize:baseSize}:{})})));
  }:undefined,'position',(form,read)=>{
    const preview=element('div','word-phonetic-preview');
    preview.setAttribute('aria-label',tools.label(['注音预览','Reading preview']));
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!submit) return;
    form.insertBefore(preview,submit);
    const update=()=>{
      const values=read();
      const clear=values.action==='remove',size=Number(values.fontSize);
      const guide=values.guide?.trim()||'';
      const rows=readings(values.units,guide);
      preview.replaceChildren(...rows.map(row=>{
        const ruby=element('ruby'),rt=element('rt');
        ruby.style.fontSize=Math.min(36,numeric(existing?.baseFontSize)||baseSize)+'pt';
        rt.hidden=clear;
        rt.textContent=clear?'':row.guide;
        rt.lang=values.language||'zh-CN';
        if(size>0)rt.style.fontSize=Math.min(48,Math.round(size*2)/2)+'pt';
        ruby.append(element('span','',row.text),rt);
        alignRuby(ruby,values.alignment||'center');
        return ruby;
      }));
      const mismatch=values.units==='characters' && guide.split(/\s+/u).length!==rows.length;
      submit.disabled=!clear && (!guide || guide.length>512 || mismatch || !(size>=.5&&size<=400));
    };
    form.addEventListener('input',update);form.addEventListener('change',update);
    update();
    return undefined;
  });
}
