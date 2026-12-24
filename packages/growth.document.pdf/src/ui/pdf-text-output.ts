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
import {button,element,field,input,textButton} from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Span={text:string;sourceType:string;start:number;end:number;rect:number[]};
export type TextSelection={pages:{page:number;text:string;spans:Span[]}[];selected:number[];skipped:{page:number}[];complete:boolean};

export function showPdfTextExport(app:Workbench,name:string,selected:number[],count:number,lifetime:AbortSignal,
  read:(params:{pageNumbers:number[];textOrder:string;nativeTextOnly:boolean},signal:AbortSignal)=>Promise<TextSelection>,
  save:(file:Blob,name:string)=>void) {
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-compose-dialog pdf-text-output');
  const title=t('提取文字','Extract text');
  dialog.setAttribute('aria-label',title);
  const heading=element('header','pdf-compose-heading');
  heading.append(element('strong','',title),button(t('关闭','Close'),()=>dialog.close(),'x'));
  const options=element('div','pdf-compose-controls');
  const label=t('页码范围','Page range');
  const range=input(label,selected.join(','));
  range.setAttribute('aria-label',label);
  options.append(field(label,range));
  const select=(label:string,choices:[string,string][])=>{
    const node=element('select');
    node.setAttribute('aria-label',label);
    for(const [value,text] of choices)node.add(new Option(text,value));
    options.append(field(label,node));
    return node;
  };
  const order=select(t('文字顺序','Text order'),[
    ['reading',t('阅读顺序','Reading order')],['geometry',t('按版面','Geometric order')],['drawing',t('绘制顺序','Drawing order')]]);
  const content=select(t('提取范围','Content'),[
    ['body',t('仅正文（含 OCR 文字层）','Body including OCR')],['native',t('仅原生可见文字','Visible native text')]]);
  const separator=select(t('页间分隔','Between pages'),[
    ['blank',t('空一行','Blank line')],['form',t('分页符','Form feed')]]);
  const area=element('div','pdf-text-output-area');
  const preview=element('textarea');
  preview.readOnly=true;preview.spellcheck=false;
  preview.setAttribute('aria-label',t('纯文本预览','Plain text preview'));
  const origins=element('ol');
  origins.setAttribute('aria-label',t('文字来源与页内位置','Text origins and page locations'));
  area.append(preview,origins);
  const sources:Record<string,string>={
    native:t('原生文字','Native'),invisible:t('不可见文字','Invisible'),
    'ocr-editable':t('可编辑 OCR','Editable OCR'),'ocr-hidden':t('隐藏 OCR','Hidden OCR'),
    outline:t('轮廓文字','Outline'), 'vector-label':t('矢量标签','Vector label'),
  };
  const status=element('div','muted');status.setAttribute('role','status');
  let timer=0,task:AbortController|undefined;
  const download=textButton(t('下载 TXT','Download TXT'),()=>{
    if(download.disabled||!preview.value)return;
    save(new Blob([preview.value],{type:'text/plain;charset=utf-8'}),name.replace(/\.pdf$/iu,'')+'-text.txt');
    dialog.close();
  },'download');
  const footer=element('footer','pdf-compose-footer');
  footer.append(status,download);
  dialog.append(heading,options,area,footer);
  const close=()=>dialog.close();
  dialog.addEventListener('close',()=>{
    task?.abort();window.clearTimeout(timer);lifetime.removeEventListener('abort',close);dialog.remove();
  },{once:true});
  lifetime.addEventListener('abort',close,{once:true});
  async function render(){
    task=new AbortController();
    const signal=AbortSignal.any([task.signal,lifetime]);
    try{
      const pageNumbers=pdfPageRange(range.value,count);
      if(!pageNumbers.length)throw new Error(t('请选择 1 至 200 个有效页面。','Select 1 to 200 valid pages.'));
      const data=await read({pageNumbers,textOrder:order.value,nativeTextOnly:content.value==='native'},signal);
      signal.throwIfAborted();
      if(data.skipped.length)throw new Error(t('无法读取以下页面，请调整范围。','Unreadable pages. Adjust the range. ')+data.skipped.map(row=>row.page).join(', '));
      preview.value=data.pages.map(p=>p.text).join(separator.value==='form'?'\f':'\n\n');
      const entries=data.pages.flatMap(page=>page.spans.map(span=>({page:page.page,span})));
      let offset=0;
      const more=textButton(t('更多来源','More sources'),()=>append(),'plus');
      function append(){
        more.remove();
        for(const {page,span} of entries.slice(offset,offset+100)){
          const item=element('li');
          const location=(span.rect??[]).map(Math.round).join(', ');
          item.append(element('small','muted',t('第 '+page+' 页','Page '+page)+' · '+(sources[span.sourceType]??span.sourceType)
            +' · '+span.start+'–'+span.end+' · ['+location+']'),element('div','',span.text));
          origins.append(item);
        }
        offset+=100;
        if(offset<entries.length)origins.append(more);
      }
      append();
      download.disabled=!preview.value.trim();
      status.textContent=download.disabled?t('所选范围无匹配文字。','No matching text in this range.'):
        'UTF-8 · '+data.pages.length+t(' 页 · 保留原有空格和换行，排除表单及批注。',' pages · Preserve spaces and line breaks. Exclude forms and annotations.')
          +(data.complete?'':t('部分文字或位置无法确认。',' Some text or positions could not be resolved.'));
    }catch(error){
      if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
    }
  }
  function refresh(){
    task?.abort();window.clearTimeout(timer);
    download.disabled=true;preview.value='';origins.replaceChildren();
    status.textContent=t('正在读取正文…','Reading text…');
    timer=window.setTimeout(()=>void render(),130);
  }
  options.addEventListener('input',refresh);options.addEventListener('change',refresh);
  document.body.append(dialog);
  dialog.showModal();refresh();
}
