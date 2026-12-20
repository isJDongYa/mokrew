import { element } from './dom.js';
import { numeric, object, records, stringValue, type Fields, type OfficeField, type OfficeTools } from './office-ribbon.js';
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

export function phoneticGuideTool(tools:OfficeTools,paragraphId:string,runs:Fields[],text:string,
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
  if(existing)fields.push({id:'action',label:['操作','Action'],value:'edit',
    options:[['edit',['编辑注音','Edit reading']],['remove',['删除注音','Remove reading']]]});
  const command={kind:'word.setPhoneticGuide',paragraphId,startOffset:start,endOffset:end};
  return tools.form(['拼音指南','Phonetic guide'],'languages',fields,editable?values=>values.action==='remove'
    ? {...command,remove:true}
    : {...command,guide:values.guide,language:values.language,alignment:values.alignment,
      fontSize:Number(values.fontSize),...(!existing?{baseFontSize:baseSize}:{})}:undefined,'position',(form,read)=>{
    const preview=element('div','word-phonetic-preview');
    preview.setAttribute('aria-label',tools.label(['注音预览','Reading preview']));
    const ruby=element('ruby'),guide=element('rt'),characters=element('span','',base);
    ruby.style.fontSize=Math.min(36,numeric(existing?.baseFontSize)||baseSize)+'pt';
    ruby.append(characters,guide);preview.append(ruby);
    const submit=form.querySelector<HTMLButtonElement>('button[type=submit]')!;
    form.insertBefore(preview,submit);
    const update=()=>{
      const values=read();
      const clear=values.action==='remove',size=Number(values.fontSize);
      guide.hidden=clear;
      guide.textContent=clear?'':values.guide?.trim()||'';
      guide.lang=values.language||'zh-CN';
      if(size>0)guide.style.fontSize=Math.min(48,Math.round(size*2)/2)+'pt';
      alignRuby(ruby,values.alignment||'center');
      submit.disabled=!clear && (!guide.textContent || guide.textContent.length>512 || !(size>=.5&&size<=400));
    };
    form.addEventListener('input',update);form.addEventListener('change',update);
    update();
    return undefined;
  });
}
