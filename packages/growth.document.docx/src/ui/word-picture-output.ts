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
import { pictureExportNames } from '@mokrew/document/drawing/picture-export';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

export const imageOutputs={
  export:['导出图片','Export pictures'],convert:['导出并改格式','Convert and export'],rename:['导出并重命名','Rename and export'],
  text:['加文字','Add text'],watermark:['加水印','Add watermark'],
  png:['另存为 PNG','Save as PNG'],jpeg:['另存为 JPEG','Save as JPEG'],raw:['提取原图','Extract original'],
} satisfies Record<string,Caption>;
export type ImageOutput={name:string;resource:string;raster?:string};
type Ui={
  label:(value:Caption)=>string;
  add:<T extends HTMLElement>(name:Caption,input:T)=>T;
  number:(value:number,min:number,max:number,step?:number)=>HTMLInputElement;
  option:(initial:string,values:readonly (readonly [string,Caption])[])=>HTMLSelectElement;
  toggle:(on:boolean)=>HTMLInputElement;
};
type Pick={item:Fields;id:string;resource:string};
export function imageOutputOptions(mode:keyof typeof imageOutputs,{label,add,number,option,toggle}:Ui){
  const single=['png','jpeg','raw'].includes(mode);
  const marked=mode==='text'||mode==='watermark';
  const format=option(mode==='jpeg'?'image/jpeg':mode==='convert'||mode==='png'||marked?'image/png':'source',[
    ['source',['原始格式','Original']],['image/png',['PNG（透明）','PNG (alpha)']],['image/jpeg',['JPEG（白底）','JPEG (white)']],
  ]);
  const naming=option(mode==='rename'?'numbered':'original',[['original',['图片名','Picture name']],['numbered',['编号','Numbered']]]);
  const prefix=element('input');prefix.value=label(['图片','Picture']);prefix.maxLength=48;
  const start=number(1,1,999999),interval=number(1,1,999999);
  const visible=toggle(single&&mode!=='raw'),unique=toggle(false);
  const content=element('input');content.value=label(['内部复核','Review']);content.maxLength=120;content.required=true;
  const size=number(28,6,500),opacity=number(mode==='text'?100:40,1,100);
  const ink=element('input');ink.type='color';ink.value='#16366b';
  const position=option(mode==='text'?'south-east':'center',[
    ['north-west',['左上','Top left']],['center',['居中','Center']],['south-east',['右下','Bottom right']],
  ]);
  if(marked){
    add(['文字','Text'],content);add(['字号（像素）','Font size (px)'],size);add(['位置','Position'],position);
    add(['不透明度（%）','Opacity (%)'],opacity);add(['文字颜色','Text color'],ink);
  }else if(!single){
    add(['导出格式','Format'],format);add(['按源文件去重','One per source'],unique);
    add(['导出裁剪区域','Visible crop only'],visible);
  }
  if(!single){
    add(['命名规则','Naming'],naming);add(['文件名前缀','Prefix'],prefix);
    add(['起始序号','Start'],start);add(['序号间隔','Interval'],interval);
  }
  const controls=()=>{
    visible.disabled=format.value==='source';unique.disabled=!visible.disabled&&visible.checked;
    start.disabled=interval.disabled=prefix.disabled=naming.value!=='numbered';
    prefix.required=!prefix.disabled;
  };
  const names=(selected:Pick[])=>{
    const seen=new Set<string>();
    const items=selected.filter(row=>{
      if(unique.checked&&!unique.disabled&&seen.has(row.resource))return false;
      seen.add(row.resource);return true;
    });
    const names=pictureExportNames(items.map(row=>({name:stringValue(row.item.name),part:row.resource})),{
      format:format.value,names:naming.value,prefix:prefix.value,start:start.valueAsNumber,interval:interval.valueAsNumber,
    });
    return new Map(items.map((row,i)=>[row.id,itemAt(names, i)]));
  };
  const draw=(canvas:HTMLCanvasElement)=>{
    const w=canvas.width,h=canvas.height,g=wordCanvasContext(canvas);
    if(marked){
      const text=content.value.trim();
      if(!text)throw new Error(label(['请填写文字','Enter text']));
      const corner=position.value==='north-west'?0:position.value==='south-east'?1:.5;
      const margin=Math.min(w,h)*.05;
      const left=margin+corner*(w-2*margin),top=margin+corner*(h-2*margin);
      g.fillStyle=ink.value;g.globalAlpha=opacity.valueAsNumber/100;
      g.textAlign=corner===0?'left':corner===1?'right':'center';
      g.textBaseline=corner===0?'top':corner===1?'bottom':'middle';
      g.font=size.valueAsNumber+'px system-ui,sans-serif';
      g.fillText(text,left,top,w-2*margin);
    }else if(format.value==='image/jpeg'){
      g.globalCompositeOperation='destination-over';g.fillStyle='#fff';g.fillRect(0,0,w,h);
    }
    const url=canvas.toDataURL(format.value,.92);
    if(!url.startsWith('data:'+format.value+';base64,'))throw new Error(label(['图片转换失败','Unable to convert picture']));
    return url;
  };
  return {single,format,controls,names,draw,visible};
}
