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
import { wordCanvasContext } from './word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { readAvailability, readOcr } from './word-action-results.js';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { wordImageOrder } from './word-image-order.js';

export type ImageTextMode='text'|'document';
type Region={x:number;y:number;width:number;height:number};
type Page={file:File;url:string;region?:Region;order:string;original?:string;edited:string;columns?:number};
type Host={
  signal:AbortSignal;
  scope:Fields;
  mode:ImageTextMode;
  source?:(signal:AbortSignal)=>Promise<File>;
  insert?:(value:string)=>Promise<void>;
  create:(value:string)=>Promise<void>;
  cancel:()=>void;
};

export function wordImageText(tools:OfficeTools,host:Host){
  const {app}=tools;
  if(!app.localRuntime || host.signal.aborted)return;
  app.popups.closeAll();
  const controller=new AbortController(),{signal}=controller;
  const pages:Page[]=[];
  let current:Page|undefined,available=false,busy=false,applying=false,accepted=false;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const title=t('图片转文字','Image to text');
  const dialog=element('dialog','word-story-dialog word-image-text');
  dialog.setAttribute('aria-label',title);
  const head=element('header','word-story-dialog-title'),body=element('div','word-story-dialog-form');
  const cancel=()=>{if(!applying)dialog.close()};
  const close=button(t('关闭','Close'),cancel,'x');
  head.append(element('strong','',title),close);
  const header=element('div','word-image-text-controls'),actions=element('div','word-story-actions');
  const message=element('div','muted');
  message.setAttribute('role','status');
  const choose=input(t('添加本机图片','Add local pictures'),'','file');
  choose.multiple=true;choose.accept='image/png,image/jpeg,image/gif,image/webp,image/bmp';
  const queue=element('select');
  queue.setAttribute('aria-label',t('原图队列','Source images'));
  const remove=button(t('移除','Remove'),()=>{
    if(!current)return;
    const index=pages.indexOf(current);
    URL.revokeObjectURL(current.url);pages.splice(index,1);
    select(Math.min(index,pages.length-1));
  });
  const mode=element('select');
  mode.setAttribute('aria-label',t('输出方式','Destination'));
  mode.append(new Option(t('提取文字','Extract text'),'text'),new Option(t('转为文档','Create document'),'document'));
  mode.value=host.mode;
  header.append(choose,queue,remove,mode);
  const display=element('div','word-image-text-display'),source=element('div','word-image-text-source');
  const image=element('img'),bounds=element('div','word-image-text-region');
  image.alt=t('原图','Source image');image.draggable=false;
  const plane=element('div','word-image-text-plane');
  plane.append(image,bounds);source.append(plane);
  const left=element('div','word-image-text-review'),right=element('div','word-image-text-review');
  const controls=element('div','word-image-text-controls');
  const full=button(t('全图','Whole image'),()=>{if(current)change(current,whole())});
  const order=element('select');
  order.setAttribute('aria-label',t('阅读顺序','Reading order'));
  order.append(new Option(t('自动分栏','Detect columns'),'auto'),new Option(t('逐行阅读','Read by row'),'rows'));
  const region=element('span','muted');
  controls.append(full,order,region);
  left.append(element('strong','',t('拖动框选识别区域','Drag to select a region')),source,controls);
  const raw=element('textarea'),edit=element('textarea');
  raw.readOnly=true;raw.setAttribute('aria-label',t('识别原文','Recognized text'));
  edit.setAttribute('aria-label',t('校正文字','Corrected text'));
  const reset=button(t('还原识别文字','Restore recognized text'),()=>{
    if(!current)return;
    current.edited=edit.value=current.original??'';sync();
  });
  const summary=element('span','muted');
  const review=element('div','word-image-text-controls');
  review.append(reset,summary);
  right.append(field(raw.ariaLabel ?? '',raw),field(edit.ariaLabel ?? '',edit),review);
  display.append(left,right);
  const dismiss=button(t('取消','Cancel'),cancel);
  const scan=textButton(t('识别当前图片','Recognize current image'),()=>task(recognize),'scan-line');
  const copy=button(t('复制校正文字','Copy corrected text'),()=>task(async()=>{
    await navigator.clipboard.writeText(edit.value);
    message.textContent=t('已复制当前图片的文字。','Copied text for the current image.');
  }));
  const insert=button(t('插入文稿','Insert text'),()=>commit(false),undefined,'primary');
  const create=button(t('新建可编辑文稿','Create editable document'),()=>commit(true),undefined,'primary');
  actions.append(dismiss,scan,copy,insert,create);
  body.append(header,display,message,actions);
  dialog.append(head,body);
  const info=t('图片仅在本机识别。请逐张校正，按队列顺序写入全部文字。','Recognition stays on this device. Review each picture before writing all text in order.');
  const absent=t('此设备没有可用的本机文字识别服务。','Local text recognition is unavailable on this device.');
  const hint=()=>!available?absent:mode.value==='text'&&!host.insert
    ?t('当前无法插入。可复制文字，或选择转为文档。','Copy the text or choose Create document. Insertion is unavailable here.'):info;

const whole=():Region=>({x:0,y:0,width:image.naturalWidth,height:image.naturalHeight});
  const modified=()=>current?.original!==undefined && current.edited!==current.original;
  function sync(){
    const page=current,ready=!!page?.region && image.complete && image.naturalWidth>0;
    const review=page?.original!==undefined;
    const complete=pages.length>0 && pages.every(entry=>entry.edited.trim());
    choose.disabled=busy||!available;queue.disabled=busy||!page;remove.disabled=busy||!page;
    close.disabled=dismiss.disabled=applying;
    mode.disabled=busy;
    full.disabled=order.disabled=scan.disabled=busy||!ready||modified();
    reset.disabled=busy||!modified();
    plane.classList.toggle('locked',full.disabled);
    edit.disabled=busy||!review;
    insert.hidden=mode.value!=='text';create.hidden=!insert.hidden;
    insert.disabled=busy||!host.insert||!complete;create.disabled=busy||!complete;
    copy.disabled=busy||!edit.value.trim();
    summary.textContent=review?t('识别栏数 ','Detected columns ')+page.columns+
      (modified()?t(' · 已校正',' · Edited'):''):'';
    for(const [index,item] of pages.entries()){
      const status=item.original===undefined?'':item.edited===item.original?t(' · 已识别',' · Recognized'):t(' · 已校正',' · Edited');
      itemAt(queue.options, index).textContent=(index+1)+' / '+pages.length+' · '+item.file.name+status;
    }
  }
  function draw(area:Region){
    const {x,y,width,height}=area;
    const scaleX=100/image.naturalWidth,scaleY=100/image.naturalHeight;
    Object.assign(bounds.style,{left:x*scaleX+'%',top:y*scaleY+'%',width:width*scaleX+'%',height:height*scaleY+'%'});
    bounds.hidden=false;
    region.textContent=x+', '+y+' · '+width+' × '+height;
  }
  function change(page:Page,area:Region){
    page.region=area;page.order=order.value;
    page.original=undefined;page.edited='';edit.value=raw.value='';
    draw(area);sync();message.textContent=hint();
  }
  function select(index:number){
    current=pages[index];const page=current;
    queue.replaceChildren(...pages.map((_,i)=>new Option('',String(i))));
    queue.selectedIndex=index;
    order.value=page?.order??'auto';
    image.hidden=!page;bounds.hidden=true;region.textContent='';
    edit.value=page?.edited??'';raw.value=page?.original??'';
    message.textContent=hint();
    if(page){
      image.onload=()=>{
        if(signal.aborted||page!==current)return;
        page.region??=whole();
        draw(page.region);sync();
      };
      image.onerror=()=>{
        if(signal.aborted||page!==current)return;
        message.textContent=t('无法打开图片，请移除并重新选择。','Cannot open this picture. Remove it and choose another.');
        sync();
      };
      image.src=page.url;
    }else image.removeAttribute('src');
    sync();
  }
  function add(files:File[]){
    if(!files.length)return;
    if(pages.length+files.length>16 ||
      [...pages.map(page=>page.file),...files].reduce((sum,file)=>sum+file.size,0)>80*1024*1024)
      throw new Error(t('每组最多 16 张图片，共 80 MiB。','Select up to 16 images, 80 MiB in total.'));
    if(files.some(file=>!/^image\/(?:png|jpeg|gif|webp|bmp)$/iu.test(file.type)))
      throw new Error(t('请选择 PNG、JPEG、GIF、WebP 或 BMP 图片。','Choose PNG, JPEG, GIF, WebP or BMP images.'));
    const index=pages.length;
    for(const file of files)pages.push({file,url:URL.createObjectURL(file),edited:'',order:'auto'});
    select(index);
  }
  choose.onchange=()=>{
    const files=Array.from(choose.files??[]);choose.value='';
    task(async()=>add(files));
  };
  queue.onchange=()=>select(queue.selectedIndex);
  mode.onchange=()=>{sync();message.textContent=hint()};
  order.onchange=()=>{if(current?.region)change(current,current.region)};
  edit.oninput=()=>{
    if(current){current.edited=edit.value;sync()}
    message.textContent=modified()?t('保留校正内容时选区已锁定。需要重选时请先还原。','Region locked while edited. Restore recognized text to change it.'):hint();
  };
  function point(e:PointerEvent){
    const rect=image.getBoundingClientRect();
    const pixel=(n:number,max:number)=>Math.max(0,Math.min(max,Math.round(n*max)));
    return {x:pixel((e.clientX-rect.left)/rect.width,image.naturalWidth),
      y:pixel((e.clientY-rect.top)/rect.height,image.naturalHeight)};
  }
  let drag:{x:number;y:number;id:number}|undefined;
  const rectangle=(e:PointerEvent,a:{x:number;y:number}):Region=>{
    const p=point(e);
    return {x:Math.min(a.x,p.x),y:Math.min(a.y,p.y),width:Math.abs(a.x-p.x),height:Math.abs(a.y-p.y)};
  };
  plane.onpointerdown=e=>{
    if(e.button||full.disabled||drag)return;
    e.preventDefault();plane.setPointerCapture(e.pointerId);drag={...point(e),id:e.pointerId};
  };
  plane.onpointermove=e=>{if(drag?.id===e.pointerId)draw(rectangle(e,drag))};
  plane.onpointerup=e=>{
    if(!current?.region||drag?.id!==e.pointerId)return;
    const area=rectangle(e,drag);drag=undefined;
    if(area.width>=8 && area.height>=8 && !full.disabled)change(current,area);
    else draw(current.region);
  };
  plane.onlostpointercapture=e=>{
    if(drag?.id===e.pointerId){drag=undefined;if(current?.region)draw(current.region)}
  };

function local(){
    signal.throwIfAborted();
    if(!app.localRuntime)throw new Error(absent);
  }
  function task(run:()=>Promise<void>){
    if(busy||signal.aborted)return;
    busy=true;sync();
    void run().catch((error:unknown)=>{
      if(!signal.aborted)message.textContent=error instanceof Error?error.message:String(error);
    }).finally(()=>{busy=false;applying=false;if(!signal.aborted)sync()});
  }
  async function recognize(){
    const page=current;if(!page?.region)return;
    const {x,y,width,height}=page.region;
    if(width*height>32_000_000 || width>16384 || height>16384)
      throw new Error(t('请缩小识别区域。','Select a smaller region.'));
    local();
    message.textContent=t('正在本机识别…','Recognizing locally…');
    const canvas=element('canvas');
    canvas.width=width;canvas.height=height;
    const ctx=wordCanvasContext(canvas);
    ctx.fillStyle='#fff';ctx.fillRect(0,0,width,height);
    ctx.drawImage(image,x,y,width,height,0,0,width,height);
    const pngBase64=canvas.toDataURL('image/png').split(',')[1];
    canvas.width=canvas.height=0;
    if(!pngBase64||pngBase64.length>16_000_000)throw new Error(t('请缩小识别区域。','Select a smaller region.'));
    const result=await app.api('document.preview',
      {...host.scope,view:'screenshot-ocr',pngBase64},signal,false,true).then(readOcr);
    local();
    const {text,columns}=wordImageOrder(result.content.lines,width/height,page.order==='auto');
    page.columns=columns;page.original=raw.value=page.edited=edit.value=text;
    message.textContent=text?hint():t('未识别出文字，请调整区域或手动录入。','No text found. Adjust the region or type the text.');
  }
  function commit(draft:boolean){
    const insertText=host.insert;
    if(busy||(!draft&&!insertText))return;
    applying=true;
    task(async()=>{
      local();
      const text=pages.map(page=>page.edited).join('\n');
      if(draft)await host.create(text);
      else if(insertText)await insertText.call(host,text);
      accepted=true;dialog.close();
    });
  }
  const end=()=>dialog.close();
  host.signal.addEventListener('abort',end,{once:true});
  dialog.addEventListener('cancel',event=>{if(applying)event.preventDefault()});
  dialog.addEventListener('close',()=>{
    controller.abort();host.signal.removeEventListener('abort',end);
    for(const page of pages)URL.revokeObjectURL(page.url);
    dialog.remove();
    if(!accepted&&!applying&&!host.signal.aborted)host.cancel();
  },{once:true});
  document.body.append(dialog);dialog.showModal();
  select(-1);
  task(async()=>{
    local();
    message.textContent=t('正在检查本机文字识别…','Checking local text recognition…');
    const result=await app.api('document.preview',
      {...host.scope,view:'ocr-languages'},signal,false,true).then(readAvailability);
    local();
    available=result.content.available;
    message.textContent=hint();
    if(available&&host.source){
      const file=await host.source(signal);
      local();add([file]);
    }
  });
}
