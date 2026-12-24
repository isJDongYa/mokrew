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
import { choiceSelect } from './sheet-inputs.js';
import { sheetPrintSeries } from './sheet-print-series.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { exportOfficePdf, officeArchive, printableClone } from '@mokrew/document/ui/office-print';
import type { PrintablePage } from '@mokrew/workbench/ui/values';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { resolveSheetPaper, sheetPaper } from './sheet-print-view.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import { renderSheetCamera } from './sheet-camera.js';
import { planPictureExport } from './sheet-picture-import.js';

type Label=(zh:string,en:string)=>string;
type Context={
  name:string;pages:readonly PrintablePage[];scope:string;selection?:string;current:Fields;visible:Fields[];
  read:(fields:Fields,signal:AbortSignal)=>Promise<Fields>;resource:(id:string)=>Promise<string>;t:Label;signal:AbortSignal;
};
type Watermark={text:string;size:number;color:string;opacity:number;angle:number;tiled:boolean};
type Options={format:'pdf'|'scan'|'png'|'jpeg';scope:string;scale:1|2;color:'color'|'grey'|'mono';mark?:Watermark};
type OutputPage=PrintablePage & {label:string;pixelWidth?:number;pixelHeight?:number;image?:string};
const imageFormat=(format:Options['format'])=>format==='png'||format==='jpeg';
const safeName=(value:string)=>value.replace(/[\\/:*?"<>|\u0000-\u001f]/gu,'-').replace(/^\.+/u,'')||'Sheet';

function markPage(node:HTMLElement,width:number,height:number,mark:Watermark){
  const overlay=element('div');
  overlay.dataset.outputWatermark='true';
  Object.assign(overlay.style,{position:'absolute',inset:'0',overflow:'hidden',pointerEvents:'none',opacity:mark.opacity/100,color:mark.color});
  const font=mark.size||Math.max(12,Math.min(72,Math.round(Math.min(width,height)/9)));
  const cols=mark.tiled?Math.max(1,Math.ceil(width/(font*Math.max(6,mark.text.length+3)))):1;
  const rows=mark.tiled?Math.max(1,Math.ceil(height/(font*4))):1;
  for(let y=0;y<rows;y++)for(let x=0;x<cols;x++){
    const item=element('span','',mark.text);
    Object.assign(item.style,{position:'absolute',left:((x+.5)*100/cols)+'%',top:((y+.5)*100/rows)+'%',
      transform:'translate(-50%, -50%) rotate('+mark.angle+'deg)',whiteSpace:'nowrap',color:mark.color,
      fontSize:font+'px',fontFamily:'sans-serif',fontWeight:'500'});
    overlay.append(item);
  }
  node.append(overlay);
}

async function sources(context:Context,options:Options,signal:AbortSignal){
  const {t,selection,current,visible,resource}=context;
  const read=(request:Fields)=>context.read(request,signal);
  const papers:OutputPage[]=[];
  if(options.scope==='pages'||context.pages.length>0&&!imageFormat(options.format)&&context.scope===options.scope){
    return context.pages.map((p,i)=>({...p,label:(p.node.dataset.sheet??'Sheet')+' · '+String(i+1)}));
  }
  const sheets=options.scope==='workbook'?visible:[current];
  for(const sheet of sheets){
    signal.throwIfAborted();
    const id=stringValue(sheet.id),name=stringValue(sheet.name);
    const range=options.scope==='selection'?selection:undefined;
    if(imageFormat(options.format)){
      const capture=await planPictureExport(read,id,range??'*',options.scale,t);
      const node=await renderSheetCamera(capture.page,resource);
      papers.push({node,width:capture.page.width,height:capture.page.height,label:name+' · '+capture.area});
      continue;
    }
    const series = await sheetPrintSeries(read, id, range);
    for (let index = 1; index <= series.count; index++) {
      const page = sheetPaper(await series.page(index));
      signal.throwIfAborted();
      papers.push({node:await resolveSheetPaper(page,resource),width:page.width,height:page.height,label:name+' · '+index});
    }
  }
  return papers;
}

// The raster is created from an off-screen clone. Its pixel size and page size are
// independent so changing the bitmap resolution cannot change pagination.
async function raster(page:OutputPage,options:Options,signal:AbortSignal):Promise<OutputPage>{
  const frame=element('div');
  frame.setAttribute('aria-hidden','true');
  Object.assign(frame.style,{position:'fixed',left:'-30000px',top:'0',width:page.width+'px',height:page.height+'px',pointerEvents:'none'});
  frame.append(page.node);document.body.append(frame);
  const pixelWidth=Math.max(1,Math.round(page.width*options.scale)),pixelHeight=Math.max(1,Math.round(page.height*options.scale));
  try{
    await document.fonts.ready;signal.throwIfAborted();
    const blob=await exportOfficeObjectImage(page.node,frame);
    const bitmap=await createImageBitmap(blob);
    const canvas=element('canvas');
    canvas.width=pixelWidth;canvas.height=pixelHeight;
    try{
      signal.throwIfAborted();
      const ctx=canvas.getContext('2d');
      if(!ctx)throw new Error('Image output unavailable');
      ctx.fillStyle='white';ctx.fillRect(0,0,pixelWidth,pixelHeight);
      ctx.drawImage(bitmap,0,0,pixelWidth,pixelHeight);
      if(options.color!=='color'){
        const pixels=ctx.getImageData(0,0,pixelWidth,pixelHeight),data=pixels.data;
        for(let i=0;i<data.length;i+=4){
          const grey=.2126*itemAt(data, i)+.7152*itemAt(data, i+1)+.0722*itemAt(data, i+2);
          data[i]=data[i+1]=data[i+2]=options.color==='mono'?(grey>=128?255:0):grey;
        }
        ctx.putImageData(pixels,0,0);
      }
    }finally{bitmap.close()}
    const image=canvas.toDataURL(options.format==='jpeg'?'image/jpeg':'image/png',.95);
    if(!image.startsWith('data:image/'))throw new Error('Image output too large');
    const node=element('img');node.alt='';node.src=image;
    Object.assign(node.style,{display:'block',width:page.width+'px',height:page.height+'px',objectFit:'fill'});
    await node.decode();
    return {...page,node,pixelWidth,pixelHeight,image};
  }finally{frame.remove()}
}

export async function prepareSheetOutput(context:Context,options:Options,signal:AbortSignal):Promise<OutputPage[]>{
  const input=await sources(context,options,signal);
  if(!input.length)throw new Error(context.t('没有可输出的页面','No pages to export'));
  const result:OutputPage[]=[];
  for(const page of input){
    signal.throwIfAborted();
    const node=printableClone(page.node);
    node.style.setProperty('--sheet-paper-scale','1');
    if(options.mark?.text)markPage(node,page.width,page.height,options.mark);
    const output={...page,node};
    result.push(options.format==='pdf'?output:await raster(output,options,signal));
  }
  signal.throwIfAborted();
  return result;
}

export async function saveSheetOutput(name:string,pages:OutputPage[],format:Options['format'],signal:AbortSignal){
  signal.throwIfAborted();
  if(!imageFormat(format))return exportOfficePdf('sheet', name, pages, signal);
  const base=safeName(name.replace(/\.[^.]+$/u,''));
  const entries:Record<string,Uint8Array>={};
  for(const [index,page] of pages.entries()){
    const encoded=page.image?.split(',')[1];
    if(!encoded)throw new Error('Missing image preview');
    const file=String(index+1).padStart(3,'0')+'-'+safeName(page.label)+'.'+format;
    entries[file]=decodeBase64(encoded);
  }
  const single=pages.length===1;
  const bytes=single?itemAt(Object.values(entries), 0):officeArchive(entries);
  const url=URL.createObjectURL(new Blob([new Uint8Array(bytes)],{type:single?'image/'+format:'application/zip'}));
  const link=element('a');link.href=url;link.download=base+(single?'.'+format:'-images.zip');
  link.click();window.setTimeout(()=>URL.revokeObjectURL(url),30000);
}

export function openSheetPrintOutput(context:Context, initialFormat:'pdf'|'png'='pdf') {
  const {t}=context;
  const title=t('输出设置','Export settings');
  const dialog=element('dialog','sheet-settings sheet-print-output');
  dialog.setAttribute('aria-label',title);dialog.style.inlineSize='min(920px,94vw)';
  const main=element('div'),params=element('div','sheet-local-body sheet-range-fields');
  Object.assign(main.style,{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(min(300px,100%),1fr))',gap:'16px'});
  const panel=element('div','sheet-local-body');
  panel.style.alignContent='start';params.style.alignContent='start';
  const preview=element('div'),status=element('div','muted'),hint=element('small','muted'),footer=element('div','sheet-settings-actions');
  status.setAttribute('role','status');status.style.overflowWrap='anywhere';
  const controls=element('div','sheet-settings-actions');
  const select=<T extends string>(name:string,items:[T,string][],value?:string)=>{
    const control=element('select');control.setAttribute('aria-label',name);
    items.forEach(([id,text])=>control.append(new Option(text,id)));
    if(value!==undefined)control.value=value;
    params.append(field(name,control));return choiceSelect(control,items);
  };
  const format=select(t('输出类型','Output type'),[['pdf',t('普通 PDF','PDF')],['scan',t('扫描型 PDF','Scanned PDF')],['png','PNG'],['jpeg','JPEG']],initialFormat);
  const scopes:[string,string][]=[['workbook',t('整个工作簿','Entire workbook')],['sheet',t('当前工作表','Current worksheet')]];
  if(context.selection)scopes.push(['selection',t('选中的区域','Selected range')+' · '+context.selection]);
  if(context.pages.length)scopes.push(['pages',t('按打印预览分页','By print-preview page')]);
  const scope=select(t('输出范围','Export range'),scopes,context.scope==='selection'?'selection':context.pages.length?'workbook':'sheet');
  const scale=select(t('输出品质','Quality'),[['2',t('标清（2 倍）','Standard (2×)')],['1',t('普通（原尺寸）','Normal (1×)')]]);
  const color=select(t('输出颜色','Output color'),[['color',t('彩色','Color')],['grey',t('灰度','Grayscale')],['mono',t('黑白','Black and white')]]);
  const water=select(t('水印设置','Watermark'),[['none',t('无水印','None')],['default',t('默认水印','Default')],['custom',t('自定义水印','Custom')]]);
  const custom=element('div','sheet-local-body');
  custom.style.gridTemplateColumns='repeat(2,minmax(0,1fr))';
  const item=(label:string,value:string,type='text',min?:number,max?:number)=>{
    const entry=input(label,value,type);
    if(min!==undefined)entry.min=String(min);
    if(max!==undefined)entry.max=String(max);
    custom.append(field(label,entry));return entry;
  };
  const text=item(t('水印文字','Watermark text'),t('严禁复制','Do not copy'));
  text.maxLength=100;
  const ink=item(t('水印颜色','Ink'),'#000000','color');
  const opacity=item(t('不透明度（%）','Opacity (%)'),'10','number',0,100);
  const angle=item(t('角度（°）','Angle (°)'),'330','number',0,360);
  const font=item(t('字号（0 自动）','Font size (0 auto)'),'0','number',0,256);
  const tile=item(t('平铺','Tile'),'','checkbox');
  params.append(custom);
  let pending=new AbortController(),token=0,timer=0,index=0,busy=false,pages:OutputPage[]=[];
  const close=()=>{
    context.signal.removeEventListener('abort',close);
    pending.abort();token++;window.clearTimeout(timer);dialog.close();dialog.remove();
  };
  const cancel=button(t('取消','Cancel'),close);
  const submit=button(t('开始输出','Export'),()=>void save(),undefined,'primary-button');
  const previous=button(t('上一页','Previous'),()=>{index--;show()}),next=button(t('下一页','Next'),()=>{index++;show()});
  function options():Options {
    const mark=water.value==='none'?undefined:water.value==='default'?
      {text:t('严禁复制','Do not copy'),size:0,opacity:10,color:'#000000',angle:330,tiled:false}:
      {text:text.value.trim(),color:ink.value,opacity:Number(opacity.value),angle:Number(angle.value),size:Number(font.value),tiled:tile.checked};
    if(mark&&(!mark.text||water.value==='custom'&&[opacity,angle,font].some(c=>!c.value||!c.validity.valid)))
      throw new Error(t('请检查水印文字、字号、角度与不透明度','Check watermark text, size, angle and opacity'));
    return {format:format.selectedValue(),scope:scope.value,scale:scale.value==='1'?1:2,color:color.selectedValue(),...optionalField('mark', mark)};
  }
  function show(){
    preview.replaceChildren();
    const page=pages[index];if(!page)return;
    const zoom=Math.min(1,(panel.clientWidth||300)/page.width,Math.max(200,window.innerHeight*.5)/page.height);
    const holder=element('div');Object.assign(holder.style,{width:page.width*zoom+'px',height:page.height*zoom+'px',overflow:'hidden',margin:'auto'});
    const node=page.node.cloneNode(true);
    if(!(node instanceof HTMLElement))return;
    Object.assign(node.style,{transformOrigin:'top left',transform:'scale('+zoom+')',maxWidth:'none'});
    holder.append(node);preview.append(holder);
    previous.disabled=index===0;next.disabled=index===pages.length-1;
    const dimensions=page.pixelWidth?page.pixelWidth+' × '+page.pixelHeight+' px':Math.round(page.width*25.4/96)+' × '+Math.round(page.height*25.4/96)+' mm';
    status.textContent=[(index+1)+' / '+pages.length,page.label,dimensions,t('白色背景','White background')].join(' · ');
  }
  function refresh(){
    if(busy)return;
    pending.abort();pending=new AbortController();
    const signal=AbortSignal.any([pending.signal,context.signal]),sequence=++token;
    const pdf=format.value==='pdf',scan=format.value==='scan';
    custom.hidden=water.value!=='custom';
    for(const control of [scale,color]){
      const row=control.closest('label');
      if(row)row.hidden=pdf;
    }
    hint.textContent=scan?t('每页转为位图，保留纸型和页序。文字将无法选取，文件大小可能变化。','Each page is rasterized without changing paper size or order. Text cannot be selected and file size may change.'):
      pdf?t('保留可选文字和打印分页。','Retain selectable text and print pagination.'):
      t('工作表逐表输出，多张图片打包为 ZIP。水印仅用于此次输出。','One image per sheet or preview page. Multiple images are saved as a ZIP. Watermarks affect this export only.');
    window.clearTimeout(timer);submit.disabled=next.disabled=previous.disabled=true;pages=[];preview.replaceChildren();
    status.textContent=t('正在生成预览…','Preparing preview…');
    timer=window.setTimeout(async()=>{
      try{
        const result=await prepareSheetOutput(context,options(),signal);
        if(sequence!==token||signal.aborted)return;
        pages=result;index=Math.min(index,pages.length-1);show();submit.disabled=false;
      }catch(error){if(sequence===token&&!signal.aborted)status.textContent=error instanceof Error?error.message:String(error)}
    },145);
  }
  async function save(){
    if(busy||submit.disabled)return;
    busy=true;submit.disabled=true;params.inert=true;cancel.disabled=true;
    try{await saveSheetOutput(context.name,pages,options().format,context.signal);close()}
    catch(error){status.textContent=error instanceof Error?error.message:String(error)}
    finally{busy=false;submit.disabled=false;params.inert=false;cancel.disabled=false}
  }
  params.oninput=refresh;
  controls.append(previous,next);panel.append(status,preview,controls,hint);
  main.append(panel,params);footer.append(cancel,submit);
  dialog.append(element('h3','',title),main,footer);dialog.oncancel=e=>{e.preventDefault();if(!busy)close()};
  context.signal.addEventListener('abort',close,{once:true});
  document.body.append(dialog);dialog.showModal();refresh();
}
