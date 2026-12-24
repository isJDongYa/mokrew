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
import { setFieldsHidden } from './pptx-field-visibility.js';
import { finite, isObject, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { officePdfBytes } from '@mokrew/document/ui/office-print';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { waitForSlideBackgrounds } from './slide-background.js';
import { presentationOutputPages } from './slide-print-view.js';
import { waitForSlideTextPaint } from './slide-text-paint.js';
import { hasDocumentEditor } from '@mokrew/workbench/ui/document-modules';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { blobBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, records, type Fields } from '@mokrew/contracts/field-values';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { presentationSources } from './presentation-sources.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readPublication = reader(shape({
  document: shape({name: text, revision: finite, path: optional(text)}),
  content: shape({presentation: isObject}),
}), 'document.preview');
const readSavedFile = reader(shape({name: text, path: text, size: finite}), 'document.save');
const readRevision = reader(shape({revision: finite}), 'document.status');

export type PresentationPrintSettings = { printWhat: string; handoutOrder?: string; colorMode: string; printHiddenSlides: boolean };
type Format = 'pdf' | 'png' | 'pictures';
type Source = {id:string;revision:number;name:string;path?:string;deck:Fields;checked:boolean;range:string};
type Renderer = (source:Source,signal:AbortSignal)=>{draw:(slide:Fields)=>HTMLElement;ready:()=>Promise<void>};
type FileResult = {name:string;path:string;size:number};
const recent = new Map<string,string>();
const folderOf = (path?:string)=>path?.match(/^(.*)[\\/][^\\/]+$/u)?.[1]||'';

async function reducePictures(page:HTMLElement,scale:number) {
  for(const img of page.querySelectorAll('img')) {
    await img.decode();
    if (!img.src.startsWith('data:image/') || img.src.startsWith('data:image/svg+xml') || !img.width || !img.height) continue;
    const factor=Math.min(1,Math.max(img.width/img.naturalWidth,img.height/img.naturalHeight)*scale);
    if(factor>=1) continue;
    const bitmap=element('canvas');
    bitmap.width=Math.max(1,Math.round(img.naturalWidth*factor));
    bitmap.height=Math.max(1,Math.round(img.naturalHeight*factor));
    const paint=bitmap.getContext('2d');
    if (!paint) throw new Error('图片画布不可用。');
    paint.imageSmoothingQuality='high';
    paint.drawImage(img,0,0,bitmap.width,bitmap.height);
    img.src=bitmap.toDataURL('image/png');
    await img.decode();
  }
}

export function openPresentationOutput(app:Workbench, tab:Tab, id:string, initial:Format, signal:AbortSignal, renderer:Renderer) {
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const workspace=tab.workspaceId;
  const scope={workspace,...toolOwnerArgs(tab)};
  const home=JSON.stringify(scope);
  const dialog=element('dialog','office-dependency-bundle pptx-assembly pptx-publish');
  const title=t('演示文稿输出','Export presentations');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const sources = presentationSources(app, scope, dialog, signal, () => {
    preview?.abort();
    exporting?.abort();
    passwords.forEach(control => { control.value = '' });
  });
  const { signal: viewing, close } = sources;
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const body=element('div','office-dependency-bundle-assets');
  const list=element('div','pptx-assembly-list');
  const settings=element('div','pptx-publish-settings');
  const rows:Source[]=[];
  let active:Source|undefined, pageIndex=0, exporting:AbortController|undefined, preview:AbortController|undefined;
  const select=(name:string,items:string[][],value:string)=>{
    const control=element('select');
    control.setAttribute('aria-label',name);
    items.forEach(([key,label])=>control.add(new Option(label,key)));
    control.value=value;
    settings.append(field(name,control));
    return control;
  };
  const box=(label:string,on=false)=>{
    const entry=input(label,'','checkbox');
    entry.checked=on;
    const wrapper=element('label','pptx-publish-check');
    wrapper.append(entry,element('span','',label));
    settings.append(wrapper);
    return entry;
  };
  const text=(label:string,kind='text')=>{
    const control=input(label,'',kind);
    if(kind==='password') control.autocomplete='new-password';
    settings.append(field(label,control));
    return control;
  };
  const format=select(t('输出类型','Output type'),[['pdf','PDF'],['scan',t('扫描型 PDF','Scanned PDF')],['png','PNG'],['jpg','JPEG'],
    ['pictures',t('图片演示文稿','Picture presentation')]],initial);
  const layout=select(t('输出内容','Content'),[['slides',t('幻灯片','Slides')],['handout',t('讲义','Handout')],
    ['notes',t('备注页','Notes')],['outline',t('大纲','Outline')]],'slides');
  const count=select(t('每页幻灯片','Slides per sheet'),[1,2,3,4,6,9].map(n=>[String(n),String(n)]),'6');
  const order=select(t('讲义顺序','Handout order'),[['row',t('水平','Horizontal')],['column',t('垂直','Vertical')]],'row');
  const colors=select(t('颜色','Colors'),[['clr',t('彩色','Color')],['gray',t('灰度','Grayscale')],['bw',t('黑白','Black and white')]],'clr');
  const quality=select(t('图片质量','Image quality'),[['3',t('高清 · 较大','High · larger')],['2',t('标准 · 适中','Standard · medium')],
    ['1',t('低品质 · 较小','Low · smaller')]],'2');
  const hidden=box(t('包含隐藏幻灯片','Include hidden slides'));
  const folders=box(t('按稿建目录','Folder per file'),true);
  const watermark=box(t('添加水印','Watermark'));
  const message=text(t('水印文字','Watermark text'));
  const placement=select(t('水印位置','Watermark position'),[['center',t('居中','Center')],['corner',t('右下','Bottom right')]],'center');
  const pdfInstalled=hasDocumentEditor('pdf');
  const protect=box(t('设置 PDF 密码','Password protection'));
  setFieldsHidden(!pdfInstalled, protect);
  const user=text(t('打开密码','Open password'),'password');
  const userAgain=text(t('确认打开密码','Confirm open password'),'password');
  const owner=text(t('编辑和提取密码','Permissions password'),'password');
  const ownerAgain=text(t('确认编辑和提取密码','Confirm permissions password'),'password');
  const rights=[
    {input:box(t('允许修改','Allow editing')),values:['content','assembly','form']},
    {input:box(t('允许复制','Allow copying')),values:['copy']},
    {input:box(t('允许批注','Allow comments')),values:['annotations']},
    {input:box(t('允许打印','Allow printing')),values:['print','printHigh']},
  ];
  const passwords=[user,userAgain,owner,ownerAgain];
  const isPdf=()=>['pdf','scan'].includes(format.value);
  const image=()=>['png','jpg'].includes(format.value);
  const directory=input(t('输出目录','Output folder'),recent.get(home)||'');
  const here=box(t('原文件位置','Source folder'),!directory.value);
  const controls=element('div','pptx-assembly-controls');
  const status=element('output');status.setAttribute('aria-live','polite');
  const results=element('div','pptx-assembly-results');
  const summary=element('span','muted');
  const viewer=element('div','pptx-publish-viewer');
  const monitor=element('div','pptx-publish-paper');
  const pager=element('div','pptx-assembly-controls');
  const counter=element('span');
  const previous=button(t('上一页','Previous'),()=>{pageIndex--; refresh()},'chevron-left');
  const next=button(t('下一页','Next'),()=>{pageIndex++; refresh()},'chevron-right');
  pager.append(previous,counter,next);
  viewer.append(monitor,pager);
  const config=element('div','pptx-publish-config');
  config.append(viewer,settings);
  const destination=element('div','pptx-assembly-controls');
  const browse=button(t('选择输出目录','Choose output folder'),()=>openPathPicker(app, {
    kind:'directory',...optionalField('workspace', workspace),...optionalField('initialDirectory', directory.value||undefined),title:directory.placeholder,accept:app.tr('confirm'),
    confirm:async ([path])=>{directory.value=path;here.checked=false;refresh()},
  }),'folder');
  destination.append(field(directory.placeholder,directory),browse);
  const choose=(value:boolean)=>{for(const row of rows)row.checked=value;renderRows()};
  const add=button(t('添加演示文稿','Add presentations'),()=>openPathPicker(app, {
    kind:'file',...optionalField('workspace', workspace),multiple:true,title,accept:app.tr('confirm'),confirm:async paths=>{
      for(const path of paths){
        if(!/\.pptx$/iu.test(path))throw new Error(t('请选择 PPTX 文稿','Select a PPTX file'));
        await sources.add(path, source => enlist(source, true));
      }
      renderRows();
    },
  }),'plus');
  controls.append(summary,button(t('全选','All'),()=>choose(true)),button(t('清空选择','Clear selection'),()=>choose(false)),add);
  const start=textButton(t('开始输出','Export'),()=>app.act(publish),'download');
  const cancel=button(t('停止输出','Stop'),()=>exporting?.abort());
  cancel.hidden=true;
  const footer=element('footer');
  footer.append(status,cancel,button(app.tr('cancel'),close),start);
  const warning=element('div','office-dependency-notice',t(
    '所选页将另存为独立 PPTX，每页只有一张背景图片，文字和对象不能单独编辑。原稿保持不变。',
    'The copy contains one background image per slide. Text and objects cannot be edited separately. Your original remains unchanged.'));
  body.append(controls,list,config,warning,destination,results);
  dialog.append(header,body,footer);

  async function enlist(sourceId:string,checked:boolean) {
    const found=rows.find(row=>row.id===sourceId);
    if(found){if(checked) found.checked=true;return false}
    const {document,content}=readPublication(await app.api(
      'document.preview',{...scope,id:sourceId,view:'workbench'},viewing));
    viewing.throwIfAborted();
    const deck=content.presentation;
    const size=records(deck.slides).length;
    const row={id:sourceId,revision:document.revision,name:document.name,...optionalField('path', document.path),deck,checked,range:size>1?'1–'+size:'1'};
    rows.push(row);
    if(sourceId===id)active=row;
    return true;
  }

  function renderRows(){
    list.replaceChildren();
    for(const row of rows){
      const line=element('div','pptx-assembly-row');
      line.dataset.presentation=row.name;
      const check=input(row.name,'','checkbox');
      check.checked=row.checked;
      check.onchange=()=>{row.checked=check.checked;if(check.checked)active=row;refresh()};
      const open=button(row.name,()=>{active=row;pageIndex=0;refresh()});
      open.title=row.path||row.name;
      const pages=input(t('输出页码','Pages')+' · '+row.name,row.range);
      pages.oninput=()=>{active=row;row.range=pages.value;pageIndex=0;refresh()};
      line.append(check,open,element('small','muted',String(records(row.deck.slides).length)),pages);
      list.append(line);
    }
    refresh();
  }
const selected=()=>rows.filter(row=>row.checked);
  const outputDir=(row:Source)=>here.checked?folderOf(row.path):directory.value.trim();
  const errorText=(e:unknown)=>e instanceof Error?e.message:String(e);
  function validate(){
    const planned=selected();
    if(!planned.length)return t('请勾选文稿','Choose a presentation');
    if(planned.some(row=>!outputDir(row)))return t('请选择输出目录','Choose an output directory');
    if(watermark.checked&&!message.value.trim())return t('请输入水印文字','Enter watermark text');
    if(isPdf()&&protect.checked){
      if(!user.value&&!owner.value)return t('请设置打开密码或编辑和提取密码','Enter at least one password');
      if(user.value!==userAgain.value||owner.value!==ownerAgain.value)return t('两次输入的密码不一致','Passwords do not match');
      if(user.value===owner.value)return t('两种密码应不同','Use different passwords');
    }
    return '';
  }
  async function mounted(row:Source,stage:HTMLElement,lifetime:AbortSignal,previewOnly:boolean) {
    const plan=renderer(row,lifetime);
    const printWhat=isPdf()?(layout.value==='handout'?'handouts'+count.value:layout.value):'slides';
    const pages=presentationOutputPages(row.deck,plan.draw,{printWhat,handoutOrder:order.value,colorMode:colors.value,
      printHiddenSlides:hidden.checked},row.range);
    if(!pages.length)throw new Error(t('没有可输出的页面','No pages in range'));
    if(previewOnly) {
      pageIndex=Math.max(0,Math.min(pageIndex,pages.length-1));
      counter.textContent=(pageIndex+1)+' / '+pages.length;
      previous.disabled=pageIndex<=0;next.disabled=pageIndex>=pages.length-1;
    }
    const visible=previewOnly?[itemAt(pages, pageIndex)]:pages;
    for(const page of visible) {
      if(watermark.checked&&message.value.trim()) {
        const overlay=element('div','pptx-output-watermark',message.value);
        const centered=placement.value==='center';
        overlay.style.cssText='position:absolute;pointer-events:none;z-index:100;max-width:84%;white-space:pre-wrap;overflow-wrap:anywhere;'+
          'color:#495667;opacity:.4;font-weight:600;line-height:1.2;font-size:'+page.width*(centered?.062:.032)+'px;'+
          (centered?'left:50%;top:50%;transform:translate(-50%,-50%) rotate(-25deg);text-align:center;':'bottom:6%;right:6%;');
        page.node.append(overlay);
      }
      stage.append(page.node);
    }
    await plan.ready();
    await Promise.all(visible.map(async({node})=>{
      await Promise.all([waitForSlideBackgrounds(node), waitForSlideTextPaint(node)]);
      await Promise.all([...node.querySelectorAll('img')].map(img=>img.decode()));
      if(format.value==='pdf')await reducePictures(node,Number(quality.value));
    }));
    await document.fonts.ready;
    lifetime.throwIfAborted();
    return visible;
  }

  function refresh(repaint=true){
    if(exporting)return;
    if(!repaint){
      for(const {input} of rights)input.disabled=!owner.value;
      status.textContent=validate();
      start.disabled=!!status.textContent;
      return;
    }
    preview?.abort();
    const work=new AbortController();
    preview=work;
    monitor.replaceChildren();
    previous.disabled=next.disabled=true;
    counter.textContent='';
    const pdf=isPdf();
    layout.disabled=!pdf;
    order.disabled=count.disabled=!pdf||layout.value!=='handout';
    quality.disabled=format.value==='pictures';
    warning.hidden=format.value!=='pictures';
    folders.disabled=!image();
    placement.disabled=message.disabled=!watermark.checked;
    protect.disabled=!pdfInstalled||!pdf;
    for(const password of passwords)setFieldsHidden(!pdf||!protect.checked, password);
    for(const {input} of rights){
      setFieldsHidden(!pdf||!protect.checked, input);
      input.disabled=!owner.value;
    }
    directory.disabled=here.checked;
    if(here.checked)directory.value=folderOf(active?.path);
    summary.textContent=selected().length+' / '+rows.length;
    status.textContent=validate();
    start.disabled=!!status.textContent;
    if(!active)return;
    const source=active;
    Array.from(list.children).forEach((row,i)=>row.toggleAttribute('data-current',rows[i]===source));
    void mounted(source,monitor,work.signal,true).then(([paper])=>{
      if(work.signal.aborted||!paper)return;
      const scale=Math.min((monitor.clientWidth-6)/paper.width,(monitor.clientHeight-6)/paper.height,1);
      paper.node.style.transformOrigin='0 0';
      paper.node.style.transform='scale('+scale+')';
      paper.node.style.margin='0';
      paper.node.style.left=(monitor.clientWidth-paper.width*scale)/2+'px';
      paper.node.style.top=(monitor.clientHeight-paper.height*scale)/2+'px';
    }).catch((error: unknown)=>{
      if(!work.signal.aborted&&source.checked){
        start.disabled=true;
        status.textContent=source.name+' · '+(error instanceof RangeError?t('页码范围无效','Invalid range'):errorText(error));
      }
    });
  }

  function showResult(item:FileResult) {
    const locateOnly=!pdfInstalled&&/\.pdf$/iu.test(item.name);
    const showFolder=()=>openPathPicker(app, {
      kind:'file',...optionalField('workspace', workspace),path:item.path,title:t('输出目录','Output directory'),
      accept:locateOnly?t('复制路径','Copy path'):t('打开','Open'),
      confirm:async ([path])=>{
        if(locateOnly)return navigator.clipboard.writeText(path);
        close();
        await app.openPath(path,workspace,undefined,tab);
      },
    });
    const entry=textButton(item.name,locateOnly?showFolder:()=>{
      close();
      app.act(()=>app.openPath(item.path,workspace,undefined,tab));
    },'file');
    entry.title=item.path;
    if(locateOnly)entry.setAttribute('aria-description',t('在输出目录中显示文件','Show this file in the output folder'));
    const reveal=button(t('打开输出目录','Show output folder'),showFolder,'folder');
    const record=element('div','pptx-assembly-controls');
    record.append(entry,element('small','muted',item.size+' B'),reveal);
    results.append(record);
    record.scrollIntoView({block:'nearest'});
  }

  async function publish(){
    if(exporting||validate())return;
    preview?.abort();
    const controller=exporting=new AbortController();
    const job=controller.signal;
    const stage=element('div');
    stage.style.cssText='position:fixed;top:0;left:-100000px;pointer-events:none';
    stage.setAttribute('aria-hidden','true');
    document.body.append(stage);
    results.replaceChildren();
    body.inert=start.disabled=true;cancel.hidden=false;
    dialog.dataset.exporting='';
    const queue=selected();
    let current:Source|undefined;
    try {
      // Reject a stale source or bad range anywhere in the batch before writing the first output.
      for(const row of queue) {
        current=row;
        const state=readRevision(await app.api('document.status',{...scope,id:row.id},job));
        if(state.revision!==row.revision)throw new Error(t('文稿已修改，请重新预览','Reopen preview after editing'));
        const source=presentationOutputPages(row.deck,()=>element('div'),{printWhat:'slides',colorMode:'clr',
          printHiddenSlides:hidden.checked},row.range);
        if(!source.length)throw new RangeError('invalid-slide-print-range');
      }
      for(const row of queue) {
        current=row;
        status.textContent=t('正在输出 ','Exporting ')+row.name;
        const pages=await mounted(row,stage,job,false);
        const name=row.name.replace(/\.[^.]+$/u,'').replace(/[\\/:*?"<>|]/gu,'_');
        const path=outputDir(row).replace(/[\\/]$/u,'')+'/'+(folders.checked&&image()?name+'/':'');
        const write=async(filename:string,options:Fields)=>{
          job.throwIfAborted();
          const file=readSavedFile(await app.api('document.save',{...scope,id:row.id,revision:row.revision,
            path:path+filename,copy:'pptx-output',...options},job));
          showResult(file);
        };
        const numbers=pages.map(p=>Number(p.node.dataset.printSourceSlide));
        if(isPdf()){
          const output:PrintablePage[]=[];
          for(const page of pages){
            job.throwIfAborted();
            if(format.value==='scan'){
              const blob=await exportOfficeObjectImage(page.node,page.node,Number(quality.value));
              const node=element('img','office-slide-print-paper');
              node.src='data:image/png;base64,'+await blobBase64(blob);
              node.style.cssText='display:block;width:100%;height:100%;object-fit:fill';
              await node.decode();
              output.push({...page,node});
            } else output.push(page);
          }
          const bytes=await officePdfBytes('slide', name,output,job);
          const protection=pdfInstalled&&protect.checked?{userPassword:user.value,ownerPassword:owner.value,
            permissions:rights.flatMap(({input,values})=>input.checked?values:[])}:undefined;
          await write(name+'.pdf',{base64:await blobBase64(new Blob([new Uint8Array(bytes)])),protection});
        } else {
          const pictures:string[]=[];
          for(const [i,page] of pages.entries()){
            job.throwIfAborted();
            let blob=await exportOfficeObjectImage(page.node,page.node,image()?Number(quality.value):1);
            if(!image()){pictures.push(await blobBase64(blob));continue}
            if(format.value==='jpg'||colors.value==='bw'){
              const bitmap=await createImageBitmap(blob);
              const canvas=element('canvas');
              canvas.width=bitmap.width;canvas.height=bitmap.height;
              const ctx=canvas.getContext('2d');
              if (!ctx) throw new Error('图片画布不可用。');
              ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(bitmap,0,0);
              bitmap.close();
              if(colors.value==='bw'){
                const pixels=ctx.getImageData(0,0,canvas.width,canvas.height);
                const data=pixels.data;
                for(let j=0;j<data.length;j+=4){
                  const color=itemAt(data, j)>=128?255:0;
                  data[j]=data[j+1]=data[j+2]=color;
                }
                ctx.putImageData(pixels,0,0);
              }
              const mime=format.value==='jpg'?'image/jpeg':'image/png';
              blob=await new Promise<Blob>((resolve,reject)=>canvas.toBlob(file=>file?resolve(file):reject(new Error(mime)),mime,.95));
            }
            const label=String(numbers[i]).padStart(Math.max(2,String(records(row.deck.slides).length).length),'0');
            await write(name+'-'+label+'.'+format.value,{base64:await blobBase64(blob),byPresentation:folders.checked});
          }
          if(!image())await write(name+t('-图片版','-pictures')+'.pptx',{pictures,pages:numbers});
        }
        stage.replaceChildren();
        if(!here.checked)recent.set(home,outputDir(row));
        else recent.delete(home);
      }
      status.textContent=t('已输出 ','Exported ')+results.childElementCount;
    }catch(error){
      status.textContent=job.aborted?t('已停止，已输出 ','Stopped. Completed ')+results.childElementCount:
        (current?.name||'')+' · '+(error instanceof RangeError&&error.message==='invalid-slide-print-range'
          ?t('页码范围无效','Invalid range'):errorText(error));
    }finally{
      delete dialog.dataset.exporting;
      stage.remove();body.inert=start.disabled=false;cancel.hidden=true;exporting=undefined;
    }
  }

  settings.oninput=event=>{
    if(passwords.some(control=>control===event.target)||rights.some(right=>right.input===event.target))return refresh(false);
    if(event.target===here&&!here.checked)directory.value=recent.get(home)||folderOf(active?.path);
    if(event.target===protect&&!protect.checked||event.target===format&&!isPdf()){
      for(const password of passwords)password.value='';
      for(const right of rights)right.input.checked=false;
      if(!isPdf())protect.checked=false;
    }
    if(event.target===layout||event.target===format)pageIndex=0;
    refresh();
  };
  directory.oninput=()=>refresh(false);
  start.disabled=body.inert=true;
  document.body.append(dialog);dialog.showModal();
  app.act(async()=>{
    try{
      await enlist(id,true);
      if(!active?.path)here.checked=false;
      for(const source of app.openPresentationTabs(tab))if(source.resource && source.resource!==id)await enlist(source.resource,false);
      renderRows();
    }finally{body.inert=false}
  });
}
