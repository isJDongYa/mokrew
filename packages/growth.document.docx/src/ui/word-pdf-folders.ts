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
import { optionalField } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { validWordPdfName, wordPdfQuality } from './word-pdf-export.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { WordPrintOptions } from './word-print-view.js';

type Prepared={
  count:number;
  select(value:string):number[]|undefined;
  save(indices:number[],name:string,path:string,quality:string,signal:AbortSignal):Promise<string>;
};
type Row={
  control:AbortController;
  valid():boolean;
  run(signal:AbortSignal):Promise<void>;
  done:boolean;
  failed:boolean;
};

export function wordPdfFolders(app:Workbench,owner:HTMLDialogElement,source:WordPrintOptions,
  prepare:(options:WordPrintOptions,signal:AbortSignal)=>Promise<Prepared>){
  const target=source.folder;
  if(!target)return;
  const title=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const root=element('dialog','word-pdf-folders');
  const caption=title('输出到文件夹','Export to folder');
  root.setAttribute('aria-label',caption);
  const heading=element('strong','',caption);
  const queue=element('div','word-pdf-queue');
  const info=element('output','word-pdf-summary');
  info.setAttribute('aria-live','polite');
  const choices=[{name:source.name,path:target.path,load:async()=>source},...source.files??[]];
  const rows=new Map<number,Row>();
  const list=element('select');
  list.setAttribute('aria-label',title('已打开的文稿','Open documents'));
  choices.forEach(({name,path},i)=>{
    const option=new Option(name,String(i));
    option.title=path;list.add(option);
  });
  const add=textButton(title('添加文件','Add file'),()=>void load(list.selectedIndex),'plus');
  const toolbar=element('div','word-pdf-add');
  toolbar.append(list,add);
  let custom:string|undefined,busy=false;
  const folder=(path:string)=>path.slice(0,Math.max(path.lastIndexOf('/'),path.lastIndexOf('\\'))+1);
  const pathText=element('output','word-pdf-destination');
  const useOriginal=input(title('源文件夹','Source folders'),'original','radio');
  const useCustom=input(title('自定义文件夹','Custom folder'),'custom','radio');
  useOriginal.name=useCustom.name='word-pdf-folder';useOriginal.checked=true;
  const pick=()=>openPathPicker(app,{
    ...optionalField('workspace', target.workspace),kind:'directory',title:title('选择 PDF 输出目录','Choose PDF output folder'),
    accept:title('选择目录','Choose folder'),initialDirectory:custom??folder(target.path),
    confirm:async([path])=>{if(path&&root.open){custom=path;useCustom.checked=true;sync()}},
  });
  useOriginal.onchange=sync;
  useCustom.onchange=()=>{
    if(custom)sync();
    else{useOriginal.checked=true;pick()}
  };
  const select=textButton(title('选择目录…','Choose folder…'),pick,'folder-open');
  const destination=element('div','word-pdf-location');
  destination.append(field(title('源文件夹','Source folders'),useOriginal),field(title('自定义文件夹','Custom folder'),useCustom),select,pathText);
  const done=textButton(title('关闭','Close'),()=>root.close(),'x');
  const begin=textButton(title('开始输出','Export'),()=>void output(),'download','primary-button');
  const retry=textButton(title('重试未完成的文件','Retry unfinished files'),()=>void output(),'refresh-cw','primary-button');
  const actions=element('div','actions');
  actions.append(info,done,retry,begin);
  const lifetime=new AbortController();
  owner.addEventListener('close',()=>root.close(),{once:true,signal:lifetime.signal});
  root.addEventListener('close',()=>{
    lifetime.abort();
    for(const row of rows.values())row.control.abort();
    root.remove();
  },{once:true});
  root.addEventListener('cancel',e=>{if(busy)e.preventDefault()});
  root.append(heading,toolbar,element('span','word-pdf-hint',title(
    '按各文稿的原纸型输出最终稿。已有同名文件会自动加序号。','Use each final document’s paper size. Existing names get a suffix.')),
    queue,destination,actions);
  owner.append(root);
  root.showModal();
  void load(0);

  function sync(){
    const pending=Array.from(rows.values()).filter(row=>!row.done);
    const valid=pending.map(row=>row.valid()).every(Boolean);
    const failed=pending.some(row=>row.failed);
    pathText.title=pathText.textContent=useCustom.checked?(custom ?? ''):title('每份文稿所在的文件夹','Each document’s folder');
    for(const [index,option] of Array.from(list.options).entries())option.disabled=rows.has(index);
    if(rows.has(list.selectedIndex)||list.selectedIndex<0)
      list.selectedIndex=Array.from(list.options).findIndex(option=>!option.disabled);
    list.disabled=add.disabled=busy||list.selectedIndex<0;
    queue.inert=destination.inert=done.disabled=busy;
    begin.hidden=failed;retry.hidden=!failed;
    retry.disabled=begin.disabled=busy||!pending.length||!valid;
    info.textContent=busy?title('正在处理…','Working…'):
      title('已完成 ','Completed ')+(rows.size-pending.length)+' / '+rows.size;
  }
  async function load(index:number){
    const item=choices[index];
    if(busy||!item||rows.has(index))return;
    busy=true;sync();
    const control=new AbortController();
    const signal=AbortSignal.any([control.signal,lifetime.signal]);
    try{
      const options=await item.load(signal);
      signal.throwIfAborted();
      if(options.folder?.path!==item.path)throw new Error(title('该文稿已变更','Document changed'));
      const prepared=await prepare(options,signal);
      signal.throwIfAborted();
      if(!prepared.count)throw new Error(title('没有可输出的页面','No pages to export'));
      const entry=element('section','word-pdf-file');
      const heading=element('strong','',item.name);
      heading.title=item.path;
      const count=element('span','',title('共 '+prepared.count+' 页',prepared.count+' pages'));
      const remove=button(title('移除文件','Remove file'),()=>{
        control.abort();rows.delete(index);entry.remove();sync();list.focus();
      },'x');
      const head=element('div','word-pdf-entry');head.append(heading,count,remove);
      const name=input(title('输出文件名','Output name'),item.name.replace(/\.[^.]+$/u,''));
      const range=input(title('页范围','Page range'),prepared.count===1?'1':'1-'+prepared.count);
      const quality=wordPdfQuality(title);
      const fields=element('div','word-pdf-fields');
      fields.append(field(title('文件名 (.pdf)','Name (.pdf)'),name),field(title('页范围','Page range'),range),
        field(title('图片质量','Image quality'),quality));
      const status=element('output');
      status.setAttribute('aria-live','polite');
      const base=()=>name.value.trim().replace(/\.pdf$/iu,'');
      const row:Row={control,done:false,failed:false,
        valid:()=>{
          const file=validWordPdfName(base()),pages=!!prepared.select(range.value)?.length;
          name.setAttribute('aria-invalid',String(!file));range.setAttribute('aria-invalid',String(!pages));
          if(!file||!pages)status.textContent=!file?title('请输入有效的文件名','Enter a valid name'):
            title('请输入 1 至 '+prepared.count+' 之间的页码','Enter pages from 1 to '+prepared.count);
          return file&&pages;
        },
        run:async signal=>{
          status.textContent=title('正在输出…','Exporting…');
          try{
            const pages=prepared.select(range.value);
            if(!pages?.length)throw new Error(title('页码范围无效','Invalid page range'));
            const directory=useCustom.checked?custom:folder(item.path);
            if(directory===undefined)throw new Error(title('请选择输出文件夹','Choose an output folder'));
            const path=await prepared.save(pages,base()+'.pdf',directory,quality.value,signal);
            row.done=true;row.failed=false;
            for(const c of [name,range,quality])c.disabled=true;
            status.textContent=path;
          }catch(error){
            if(signal.aborted)return;
            row.failed=true;
            status.textContent=title('输出失败，','Export failed. ')+(error instanceof Error?error.message:String(error));
          }
          entry.dataset.state=row.done?'complete':'failed';
        },
      };
      fields.oninput=()=>{status.textContent='';sync()};
      entry.append(head,fields,status);rows.set(index,row);queue.append(entry);
      busy=false;sync();name.focus();name.select();
    }catch(error){
      control.abort();busy=false;sync();
      info.textContent=error instanceof Error?error.message:String(error);
    }
  }
  async function output(){
    if(busy||begin.disabled)return;
    busy=true;sync();
    try{
      for(const row of rows.values()){
        if(lifetime.signal.aborted)break;
        if(!row.done)await row.run(lifetime.signal);
      }
    }finally{busy=false;sync()}
  }
}
