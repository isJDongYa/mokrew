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
import type {OfficeFile} from '@mokrew/document/ui/office-workbench';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type {PdfPageImportSource} from './pdf-page-import-preview.js';
import { pdfPageRange } from '@mokrew/document/ui/page-range';
import type {Workbench} from '@mokrew/growth.web/ui/web';

export type PreparedPdfSource={name:string;pages:number;dataBase64:string;details?:string};
type Entry={file:OfficeFile;node:HTMLLIElement;pages:HTMLInputElement;report:HTMLElement;content?:PreparedPdfSource};
type Options={
  after:number;total:number;files:OfficeFile[];signal:AbortSignal;
  prepare:(file:OfficeFile,signal:AbortSignal)=>Promise<PreparedPdfSource>;
  preview:(sources:PdfPageImportSource[])=>void;
  download?:(data:Blob,name:string)=>void;
};

export function showPdfPageSources(app:Workbench,options:Options) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  if(options.files.length>16)throw new Error(local('每批最多 16 份文件。','Choose at most 16 files.'));
  const dialog=element('dialog','pdf-scan-preview pdf-page-sources');
  const batch=!!options.download;
  const title=batch?local('批量转为 PDF','Batch export to PDF'):local('从文件插入页面','Insert pages from files');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const cancel=new AbortController();
  const signal=AbortSignal.any([options.signal,cancel.signal]);
  const close=()=>dialog.close();
  header.append(element('strong','',title),button(local('关闭','Close'),close,'x'));
  const body=element('div');
  const entries:Entry[]=[];
  const list=element('ol');
  const where=local('插到第几页之后（0 为开头）','Insert after page (0 for start)');
  const after=input(where,String(options.after),'number');
  after.min='0';after.max=String(options.total);
  const status=element('p','muted');
  status.setAttribute('role','status');
  const footer=element('footer');
  const next=textButton(batch?local('下载生成的 PDF','Download PDFs'):local('预览插入结果','Preview insertion'),()=>app.act(async()=>{
    if(options.download){
      const names=new Set<string>();
      for(const entry of entries){
        if(!entry.content)continue;
        const stem=entry.file.name.replace(/\.[^.]+$/u,'');
        let name=stem+'.pdf';
        for(let n=2;names.has(name.toLowerCase());n++)name=stem+' ('+n+').pdf';
        names.add(name.toLowerCase());
        const bytes=Uint8Array.from(atob(entry.content.dataBase64),c=>c.charCodeAt(0));
        options.download(new Blob([bytes],{type:'application/pdf'}),name);
        entry.report.textContent=entry.content.pages+local(' 页 · 已请求下载 ',' pages · Requested ')+name;
      }
      status.textContent=local('已请求下载 ','Requested downloads ')+names.size+' / '+entries.length;
      return;
    }
    let position=Number(after.value)+1;
    if(!after.value||!Number.isInteger(position)||position<1||position>options.total+1){
      status.textContent=local('请输入有效的插入位置。','Enter a valid insertion position.');
      after.focus();
      return;
    }
    const sources:PdfPageImportSource[]=[];
    for(const {file,content,pages} of entries) {
      if(!content)return;
      const pageNumbers=pdfPageRange(pages.value,content.pages,200,true);
      if(!pageNumbers.length) {
        status.textContent=file.name+local(' 的来源页码无效。',' has an invalid page range.');
        pages.focus();
        return;
      }
      sources.push({name:file.name,path:file.path,edit:{operation:'importPages',position,pageNumbers,dataBase64:content.dataBase64}});
      position+=pageNumbers.length;
    }
    if(sources.reduce((n,item)=>n+String(item.edit.dataBase64).length,0)>80*1024*1024){
      status.textContent=local('生成的页面超过导入大小限制。','The generated pages exceed the import limit.');
      return;
    }
    close();
    options.preview(sources);
  }),'eye');
  next.disabled=true;
  footer.append(textButton(local('取消','Cancel'),close,'x'),next);
  if(!batch)body.append(field(where,after),element('p','muted',local('按列表和所填页码的顺序导入。图片保留方向，UTF-8 文本使用本机可用字体。','Insert in list and page order. Image orientation is retained. UTF-8 text uses local fonts.')));
  if(options.files.some(f=>/\.(?:docx|xlsx|pptx)$/iu.test(f.name)))body.append(element('p','muted',local(
    'Office 来源按打印版式生成静态图片页，不保留可编辑文字、表格或动画。每份最多 64 页。',
    'Office print pages are static images. Text, tables and animations are not editable. Up to 64 pages per file.')));
  body.append(list,status);
  function sync(){
    for(const [i,entry] of entries.entries()){
      list.append(entry.node);
      const [up,down]=entry.node.querySelectorAll('button');
      if(up)up.disabled=i===0;
      if(down)down.disabled=i===entries.length-1;
    }
    next.disabled=batch?!entries.some(entry=>entry.content):!entries.length||entries.some(entry=>!entry.content);
  }
  for(const file of options.files){
    const node=element('li');
    const label=element('strong','',file.name);
    const pages=input(local('来源页码 · ','Pages · ')+file.name);
    pages.disabled=true;
    const report=element('span','muted',local('正在读取…','Reading…'));
    const entry:Entry={file,node,pages,report};
    function move(by:number) {
      const at=entries.indexOf(entry);
      entries.splice(at,1);
      if(by)entries.splice(at+by,0,entry);
      else node.remove();
      sync();
    }
    const buttons=element('div');
    buttons.append(label,button(local('上移','Move up')+' · '+file.name,()=>move(-1),'arrow-up'),
      button(local('下移','Move down')+' · '+file.name,()=>move(1),'arrow-down'),
      button(local('移除','Remove')+' · '+file.name,()=>move(0),'x'));
    node.append(buttons);
    if(!batch)node.append(field(local('来源页码','Source pages'),pages));
    node.append(report);
    entries.push(entry);
  }
  sync();
  dialog.append(header,body,footer);
  dialog.addEventListener('close',()=>{
    cancel.abort();
    options.signal.removeEventListener('abort',close);
    dialog.remove();
  },{once:true});
  options.signal.addEventListener('abort',close,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  void (async()=>{
    for(const entry of [...entries]){
      if(signal.aborted)return;
      if(!entries.includes(entry))continue;
      try {
        const content=await options.prepare(entry.file,signal);
        if(signal.aborted)return;
        if(!Number.isSafeInteger(content.pages)||content.pages<=0||!content.dataBase64)
          throw new Error(local('未生成有效页面。','No page was generated.'));
        entry.content=content;
        entry.pages.value=content.pages===1?'1':'1–'+content.pages;
        entry.pages.disabled=false;
        entry.report.textContent=content.pages+local(' 页',' pages')+(content.details?' · '+content.details:'');
      } catch(error) { entry.report.textContent=error instanceof Error?error.message:String(error) }
    }
    if(!signal.aborted)sync();
  })();
}
