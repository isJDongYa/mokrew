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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordCanvasContext } from './word-dom.js';
import { corrections, comparePictures, retouchPicture, type Correction } from './word-picture-retouch.js';
import { imageOutputs, imageOutputOptions, type ImageOutput } from './word-picture-output.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { WordWorkbench } from './word-workbench.js';
import { itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

const pictureTasks={
  ...imageOutputs,...corrections,
  compress:['图片压缩','Compress pictures'],size:['修改尺寸','Resize pictures'],
  crop:['批量裁剪','Crop pictures'],rotate:['旋转所有图片','Rotate pictures'],
} satisfies Record<string,Caption>;
export type WordPictureTask=keyof typeof pictureTasks;
export function pictureBatchMenu(view:WordWorkbench,locked:boolean,current=''){
  const {tools}=view;
  const item=(action:WordPictureTask,short:Caption,title:Caption)=>({
    label:tools.label(current?short:title),run:()=>view.processWordPictures?.(action,current),
  });
  return tools.menu(current?['批量处理图片','Batch picture tools']:['图片批量处理','Batch pictures'],'images',locked?[]:[
    item('export',imageOutputs.export,['导出文档内图片','Export document pictures']),
    item('convert',imageOutputs.convert,imageOutputs.convert),
    item('rename',imageOutputs.rename,imageOutputs.rename),
    item('compress',['压缩体积','Compress pictures'],['图片批量压缩','Compress pictures']),
    item('size',['修改尺寸','Resize pictures'],['图片批量改尺寸','Resize pictures']),
    item('crop',['裁剪','Crop'],['图片批量裁剪','Crop pictures']),
    item('straighten',corrections.straighten,corrections.straighten),
    item('removeMany',corrections.removeMany,corrections.removeMany),
    item('rotate',['旋转','Rotate'],pictureTasks.rotate),
    item('text',imageOutputs.text,imageOutputs.text),item('watermark',imageOutputs.watermark,['图片批量加水印','Watermark pictures']),
  ]);
}

type Source={base64:string;mime:string};
type Asset={mime:'image/png'|'image/jpeg';base64:string;image:HTMLImageElement;bytes:number};
type Crop={top:number;bottom:number;left:number;right:number};
type Preview={commands:WordCommand<'word.replaceImage'|'word.setImageProperties'>[];image:string;size:string;bytes?:number};
type FilePlan={whole:boolean;discard:boolean;pictures:{drawingId:string;mimeType:string;base64:string}[]};
type FileCopy={
  measure(plan:FilePlan,signal:AbortSignal):Promise<{sourceSize:number;size:number}>;
  save(plan:FilePlan,finish:()=>void):void;
};
type Host={copy?:FileCopy;save:(items:ImageOutput[],single:boolean)=>void;read:(id:string)=>Promise<Source>;valid:()=>boolean;signal:AbortSignal};
const blank={top:0,bottom:0,left:0,right:0};
const bytes=(data:string)=>data.length*3/4-(data.endsWith('==')?2:data.endsWith('=')?1:0);
const cm=(value:number)=>Math.round(value*254/72)/100;
const pct=(value:number)=>Math.round(value*1000)/1000;

function bodyPictures(blocks:Fields[]):Fields[] {
  return blocks.flatMap(item=>{
    if(item.type==='image'&&item.drawingId)return [item];
    if(item.type==='table')return records(item.rows).flatMap(row=>records(row.cells).flatMap(cell=>bodyPictures(records(cell.blocks))));
    return [];
  });
}

function cropOf(item:Fields):Crop{
  const v=object(item.crop);
  return {top:numeric(v.top),bottom:numeric(v.bottom),left:numeric(v.left),right:numeric(v.right)};
}

function clipped(image:HTMLImageElement,crop:Crop,scale:number){
  const w=image.naturalWidth,h=image.naturalHeight;
  const width=w*(100-crop.left-crop.right)/100,height=h*(100-crop.top-crop.bottom)/100;
  const canvas=element('canvas');
  canvas.width=Math.max(1,Math.round(width*scale));canvas.height=Math.max(1,Math.round(height*scale));
  const g=wordCanvasContext(canvas);
  g.imageSmoothingQuality='high';
  g.drawImage(image,w*crop.left/100,h*crop.top/100,width,height,0,0,canvas.width,canvas.height);
  return canvas;
}

export function frameWordPicture(source:number,ratio:number,x:number,y:number):Crop{
  const horizontal=Math.max(0,1-ratio/source),vertical=Math.max(0,1-source/ratio);
  return {left:pct(x*horizontal),right:pct((100-x)*horizontal),top:pct(y*vertical),bottom:pct((100-y)*vertical)};
}

function resize(item:Fields,width:number,height:number,locked:boolean) {
  const w=width*72/2.54,h=locked?w*numeric(item.height)/numeric(item.width):height*72/2.54;
  return {width:w,height:h,lockAspect:locked};
}

export function wordPictureBatch(tools:WordTools,word:Fields,task:WordPictureTask,current:string,host:Host){
  const label=(value:Caption)=>tools.label(value);
  const isCorrection=(value:string):value is Correction=>Object.hasOwn(corrections,value);
  const isExport=(value:string):value is keyof typeof imageOutputs=>Object.hasOwn(imageOutputs,value);
  const correction=isCorrection(task)?task:undefined;
  const exportTask=isExport(task)?task:undefined;
  const single=['png','jpeg','raw'].includes(task);
  const pictures=bodyPictures(records(word.blocks)).filter(item=>!single||item.drawingId===current);
  const dialog=element('dialog','word-settings word-picture-batch');
  const title=label(host.copy?['文件压缩','Compress file']:pictureTasks[task]);
  dialog.setAttribute('aria-label',title);dialog.dataset.task=task;
  const form=element('form'),header=element('h2','',title);
  const fields=element('div','word-settings-page');
  const display=element('div','word-batch-list'),summary=element('output','word-batch-summary');
  const error=element('div','word-settings-error');
  const footer=element('div','word-settings-footer');
  const apply=button(label(host.copy?['另存压缩副本…','Save compressed copy…']:exportTask?['导出…','Export…']:['应用','Apply']),()=>{},undefined,'primary');
  apply.type='submit';apply.disabled=true;
  footer.append(button(label(['取消','Cancel']),()=>dialog.close()),apply);
  const add=<T extends HTMLElement>(name:Caption,input:T)=>{
    const caption=label(name);
    input.setAttribute('aria-label',caption);
    const row=element('label','',caption);row.append(input);fields.append(row);
    return input;
  };
  const number=(value:number,min:number,max:number,step=1)=>{
    const field=element('input');field.type='number';
    field.value=String(value);field.min=String(min);field.max=String(max);field.step=String(step);
    return field;
  };
  const option=(initial:string,values:readonly (readonly [string,Caption])[])=>{
    const select=element('select');
    for(const [value,title]of values)select.add(new Option(label(title),value));
    select.value=initial;return select;
  };
  const toggle=(on:boolean)=>{const field=element('input');field.type='checkbox';field.checked=on;return field};
  const method=host.copy&&add(['压缩方式','Compression'],option('pictures',[
    ['pictures',['仅处理图片','Pictures only']],['all',['压缩整份文稿','Entire document']],
  ]));
  const range=add(['范围','Range'],option((task==='compress'||task==='remove'||task==='sharpen'||single)&&current?'current':'all',[
    ['current',['当前图片','Current picture']],['all',['正文全部图片','All body pictures']],['custom',['勾选图片','Selected pictures']],
  ]));
  itemAt(range.options, 0).disabled=!current;
  range.disabled=single;
  const output=exportTask&&imageOutputOptions(exportTask,{label,add,option,number,toggle});
  const auto=toggle(true);
  const amount=task==='straighten'?number(0,-45,45,.1):task==='sharpen'?number(65,1,200):number(20,0,100);
  if(task==='straighten'){
    add(['自动检测倾斜','Detect skew'],auto);
    add(['矫正角度（°）','Correction (°)'],amount);
  }else if(correction)add(task==='sharpen'?['锐化强度（%）','Sharpening (%)']:['背景容差','Tolerance'],amount);
  const fixed=object(object(word.settings).officeSettings).discardImageEditingData===true;
  const factor=number(50,1,100),quality=number(82,1,100),discard=toggle(fixed);
  const width=number(6,.01,352,.01),height=number(4,.01,352,.01),lock=toggle(true);
  const ratio=option('1',[['1',['正方形','Square']],[String(4/3),['4 ∶ 3','4 ∶ 3']],[String(16/9),['16 ∶ 9','16 ∶ 9']],['0.75',['3 ∶ 4','3 ∶ 4']]]);
  const rotation=option('90',[['90',['向右 90°','90° right']],['-90',['向左 90°','90° left']],['180',['旋转 180°','180°']]]);
  if(task==='compress'){
    add(['像素尺寸（%）','Resolution (%)'],factor);add(['JPEG 质量（%）','JPEG quality (%)'],quality);
    add(['丢弃裁剪区和原始编辑数据','Discard cropped areas and editing data'],discard);discard.disabled=fixed;
  }else if(task==='size'){
    add(['宽度（厘米）','Width (cm)'],width);add(['高度（厘米）','Height (cm)'],height);
    add(['锁定各图纵横比','Lock each aspect ratio'],lock);height.disabled=true;
  }else if(task==='crop')add(['裁剪比例','Crop ratio'],ratio);
  else if(task==='rotate')add(['旋转方向','Rotation'],rotation);
  const notice=element('p','word-batch-note');
  const checked=(id:string)=>range.value==='all'||range.value==='current'&&current===id;
  const cache=new Map<string,Promise<Asset>>();
  const source=(key:string)=>{
    const saved=cache.get(key);
    if(saved)return saved;
    const loading=host.read(key).then(async (data): Promise<Asset>=>{
      if(data.mime!=='image/png'&&data.mime!=='image/jpeg')throw new Error(label(['需要 PNG 或 JPEG 图片','Use a PNG or JPEG picture']));
      const image=new Image();image.src='data:'+data.mime+';base64,'+data.base64;await image.decode();
      return {base64:data.base64,mime:data.mime,image,bytes:bytes(data.base64)};
    });
    cache.set(key,loading);
    return loading;
  };
  const rows=pictures.map((item,i)=>{
    const id=stringValue(item.drawingId),resource=stringValue(item.resourceId);
    const row=element('div','word-batch-item');row.dataset.source=id;
    const check=toggle(checked(id)),thumbnail=element('img'),description=element('span');
    const name=stringValue(item.alt||item.name)||label(['图片','Picture'])+' '+(i+1);
    const title=element('label');title.append(check,name);
    const details=element('div');details.append(title,description);
    const x=number(50,0,100),y=number(50,0,100);
    if(task==='crop'){
      for(const [control,axis]of [[x,'X'],[y,'Y']] as const){
        const line=element('label','',axis+' %');line.append(control);details.append(line);
        control.setAttribute('aria-label',axis+' '+name);
      }
    }
    const sources=object(item.pictureSources);
    const mime=object(sources.preview).mimeType;
    const blocked=!resource||item.pictureUnavailable||item.vectorResourceId||sources.linked||
      (mime&&mime!=='image/png'&&mime!=='image/jpeg');
    if(blocked){check.checked=false;check.disabled=x.disabled=y.disabled=true;description.textContent=label(['此图保留原样','Kept unchanged'])}
    const compare=button(label(['比较原图','Compare'])+' '+name,()=>{
      const original=cache.get(resource);
      if(!original||!thumbnail.src)return;
      tools.app.act(async()=>{
        const asset=await original;
        if(dialog.open&&host.valid())comparePictures(tools,dialog,asset.image.src,thumbnail.src);
      });
    },undefined,'word-batch-compare');
    compare.replaceChildren(thumbnail);compare.disabled=!!blocked;compare.title=label(['比较原图','Compare']);
    row.append(compare,details);display.append(row);
    return {item,id,resource,row,check,thumbnail,description,x,y};
  });
  const preview=(entry:typeof rows[number],asset:Asset):Preview=>{
    const {id:drawingId,item,x,y}=entry;
    const {image,mime}=asset;
    if(correction)return retouchPicture(tools,correction,image,drawingId,amount.valueAsNumber,auto.checked);
    const old=cropOf(item),sourceWidth=image.naturalWidth,sourceHeight=image.naturalHeight;
    const style=(values:Omit<WordCommand<'word.setImageProperties'>,'kind'|'drawingId'>)=>({kind:'word.setImageProperties' as const,drawingId,...values});
    const size=(w:number,h:number)=>cm(w)+' × '+cm(h)+' cm';
    if(task==='compress'){
      const canvas=clipped(image,discard.checked?old:blank,factor.valueAsNumber/100);
      const url=canvas.toDataURL(mime,quality.valueAsNumber/100),base64=itemAt(url.split(','), 1);
      if(!base64)throw new Error(label(['无法生成预览','Cannot prepare preview']));
      const length=bytes(base64);
      const commands:WordCommand<'word.replaceImage'|'word.setImageProperties'>[]=[{kind:'word.replaceImage' as const,drawingId,base64,mimeType:mime,
        fileName:'image-'+drawingId+(mime==='image/png'?'.png':'.jpg'),preservePhotoSource:!discard.checked}];
      if(discard.checked&&Object.values(old).some(Boolean))commands.push(style({crop:blank}));
      return {commands,image:url,bytes:length,size:mime.slice(6).toUpperCase()+'  '+sourceWidth+' × '+sourceHeight+' → '+
        canvas.width+' × '+canvas.height+' px · '+asset.bytes+' → '+length+' B'};
    }
    if(task==='rotate'){
      const angle=(numeric(item.rotation)+Number(rotation.value)+360)%360;
      return {commands:[style({rotation:angle})],image:image.src,size:numeric(item.rotation)+'° → '+angle+'°'};
    }
    if(task==='size'){
      const result=resize(item,width.valueAsNumber,height.valueAsNumber,lock.checked);
      if(result.height>10000||result.height<.01)throw new Error(label(['高度超出范围','Height is outside the allowed range']));
      return {commands:[style(result)],image:image.src,size:size(numeric(item.width),numeric(item.height))+' → '+size(result.width,result.height)};
    }
    const value=Number(ratio.value),crop=frameWordPicture(image.naturalWidth/image.naturalHeight,value,x.valueAsNumber,y.valueAsNumber);
    const w=Math.min(numeric(item.width),numeric(item.height)*value),h=w/value;
    const sample=clipped(image,crop,Math.min(1,240/Math.max(sourceWidth,sourceHeight)));
    return {commands:[style({crop,width:w,height:h})],image:sample.toDataURL(),size:size(w,h)+' · X '+crop.left+'%  Y '+crop.top+'%'};
  };
  let version=0,commands:WordCommand<'word.replaceImage'|'word.setImageProperties'>[]=[],exports:ImageOutput[]=[],busy=false;
  let candidate:FilePlan|undefined,measurement:AbortController|undefined;
  const update=async()=>{
    candidate=undefined;
    measurement?.abort();
    const round=++version;apply.disabled=true;commands=[];error.textContent='';
    height.disabled=lock.checked;amount.disabled=task==='straighten'&&auto.checked;output?.controls();exports=[];
    notice.textContent=host.copy
      ?method?.value==='all'
        ?label(['另存时压缩勾选图片，并重新压缩全部文稿部件。','Reduce selected pictures and recompress all package parts in a copy.'])
        :label(['仅压缩勾选的正文 PNG 和 JPEG，其他部件保留原始压缩数据。','Reduce selected body PNG and JPEG pictures in a copy.'])
      :output
      ?label(['导出为本地文件。重名时自动加序号，原图和文档保持不变。','Exports local copies with unique names. Original pictures and the document stay unchanged.'])
      :correction?label(['点击缩略图对照原图和预览。只替换勾选图片的像素，取消不更改文稿。','Click a thumbnail to compare. Only checked pictures will be replaced.'])
      :task==='compress'&&discard.checked
      ?label(['应用后只保留裁剪框内的图像。保存前可撤销。','Applying keeps the visible crop only. You can undo the change.'])
      :label(['仅处理正文中的内嵌 PNG 和 JPEG。未勾选的图片保持原样。','Only embedded PNG and JPEG body pictures are processed. Unchecked pictures are unchanged.']);
    const selected=rows.filter(row=>row.check.checked);
    const stats=selected.length+' / '+rows.length+' · '+new Set(selected.map(r=>r.resource)).size+label([' 个源文件',' source files']);
    summary.textContent=stats;
    if(!form.checkValidity()||busy){display.setAttribute('aria-busy','false');return}
    let names:Map<string,string>|undefined;
    try{names=output?.names(selected)}catch(reason){error.textContent=String(reason);display.setAttribute('aria-busy','false');return}
    display.setAttribute('aria-busy','true');
    const next:Preview['commands']=[],files:ImageOutput[]=[];
    let original=0,estimate=0,failed=false;
    for(const row of rows){
      if(round!==version||!dialog.open)return;
      if(row.check.disabled)continue;
      const on=row.check.checked;
      row.row.toggleAttribute('data-checked',on);
      row.x.disabled=row.y.disabled=!on;
      try{
        const asset=await source(row.resource);
        if(round!==version||!dialog.open)return;
        if(!on){
          row.thumbnail.src=asset.image.src;row.thumbnail.style.transform='';
          row.description.textContent=asset.image.naturalWidth+' × '+asset.image.naturalHeight+' px · '+asset.bytes+' B';
          continue;
        }
        if(output){
          const name=names?.get(row.id),image=asset.image;
          row.thumbnail.src=image.src;
          if(!name){
            row.description.textContent=label(['已选择相同源文件','Shared source already selected']);
            continue;
          }
          const next:ImageOutput={name,resource:row.resource};
          let width=image.naturalWidth,height=image.naturalHeight;
          if(output.format.value!=='source'){
            const canvas=clipped(image,output.visible.checked?cropOf(row.item):blank,1);
            const url=output.draw(canvas), raster=url.split(',')[1];
          if(raster!==undefined)next.raster=raster;
          else delete next.raster;
            row.thumbnail.src=url;width=canvas.width;height=canvas.height;
          }
          row.description.textContent=name+' · '+width+' × '+height+' px';
          files.push(next);continue;
        }
        const result=preview(row,asset);
        row.thumbnail.src=result.image;
        const first = itemAt(result.commands, 0);
        const rotation = first.kind==='word.setImageProperties' ? first.rotation : undefined;
        row.thumbnail.style.transform='rotate('+numeric(rotation??row.item.rotation)+'deg)';
        row.thumbnail.style.aspectRatio=task==='size'?numeric(itemAt(result.commands, 0).width)+'/'+numeric(itemAt(result.commands, 0).height):'';
        row.description.textContent=result.size;
        original+=asset.bytes;estimate+=result.bytes??0;
        next.push(...result.commands);
      }catch(reason){
        if(round!==version)return;
        row.thumbnail.removeAttribute('src');
        row.description.textContent=reason instanceof Error?reason.message:String(reason);failed||=on;
      }
    }
    if(round!==version)return;
    if(output)summary.textContent=stats+' · '+files.length+label([' 个文件',' files']);
    if(estimate)summary.textContent=stats+' · '+label(['按引用合计 ','By reference '])+original+' → '+estimate+' B';
    if(failed)error.textContent=label(['请取消勾选无法处理的图片。','Deselect pictures that could not be processed.']);
    const whole=method?.value==='all';
    if(host.copy&&!failed&&(whole||next.length)){
      const pictures=next.filter(item=>item.kind==='word.replaceImage').map(item=>({
        drawingId:stringValue(item.drawingId),mimeType:stringValue(item.mimeType),base64:stringValue(item.base64),
      }));
      const plan={pictures,whole,discard:discard.checked};
      measurement=new AbortController();
      const signal=AbortSignal.any([measurement.signal,host.signal]);
      try{
        const {sourceSize,size}=await host.copy.measure(plan,signal);
        if(round!==version||signal.aborted)return;
        summary.append(' · '+label(['原文件 ','Original file '])+sourceSize+' B · '+label(['预计副本 ','Estimated copy '])+size+' B');
        if(size>=sourceSize&&sourceSize>0)summary.append(label(['（体积未减小）',' (no size reduction)']));
        candidate=plan;
      }catch(reason){
        if(round!==version||signal.aborted)return;
        error.textContent=reason instanceof Error?reason.message:String(reason);
      }
    }
    display.setAttribute('aria-busy','false');commands=next;
    exports=files;apply.disabled=host.copy?!candidate:failed||!(output?files:commands).length;
  };
  form.addEventListener('change',event=>{
    if(event.target===range&&range.value!=='custom')for(const row of rows)row.check.checked=!row.check.disabled&&checked(row.id);
    else if(rows.some(row=>event.target===row.check))range.value='custom';
    void update();
  });
  form.addEventListener('input',event=>{
    if(event.target instanceof HTMLInputElement&&['number','text','color'].includes(event.target.type))void update();
  });
  form.onsubmit=async event=>{
    event.preventDefault();if(busy||apply.disabled)return;
    if(!host.valid()){error.textContent=label(['文档已变化，请重新打开图片工具。','The document changed. Reopen picture tools.']);return}
    if(host.copy){if(candidate)host.copy.save(candidate,()=>dialog.close());return}
    if(output){dialog.close();host.save(exports,output.single);return}
    busy=true;apply.disabled=true;
    try{
      await tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
      dialog.close();
    }catch(reason){busy=false;error.textContent=String(reason);apply.disabled=false}
  };
  form.append(header,fields,notice,display,summary,error,footer);
  dialog.append(form);tools.app.popups.closeAll();document.body.append(dialog);
  const close=()=>dialog.close();
  host.signal.addEventListener('abort',close,{once:true});
  dialog.onclose=()=>{version++;measurement?.abort();cache.clear();dialog.remove();host.signal.removeEventListener('abort',close)};
  dialog.showModal();void update();
}
