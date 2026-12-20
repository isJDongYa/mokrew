import { object, numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {flag,openWordSettings,opt,unit} from './word-settings.js';

export function paintPictureStyle(surface:HTMLElement,style:Fields) {
  const width=numeric(style.borderWidth);
  const image=surface.querySelector('img');
  if (image) image.style.opacity=style.transparency ? String((100-numeric(style.transparency))/100) : '';
  if (image) image.style.filter=[style.grayscale?'grayscale(1)':'',style.brightness?'brightness('+(1+numeric(style.brightness)/100)+')':'',
    style.contrast?'contrast('+(1+numeric(style.contrast)/100)+')':''].filter(Boolean).join(' ');
  surface.style.border=width>0?width+'pt solid #'+stringValue(style.borderColor):'';
  surface.style.boxSizing='border-box';
  surface.style.boxShadow=style.effect==='shadow'?'3pt 3pt 4pt rgb(0 0 0 / 35%)':
    style.effect==='glow'?'0 0 6pt 2pt rgb(100 149 237 / 65%)':'';
}

export function pictureStyleTool(tools:OfficeTools,picture:Fields,readOnly:boolean) {
  const title=['图片样式','Picture style'] as const;
  const original=object(picture.pictureStyle);
  const id=stringValue(picture.drawingId);
  return tools.action(title,'paintbrush',anchor=>{
    const pane=anchor.closest('.document-pane')??document;
    const frame=pane.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(id)+'"][data-selected] .word-picture-surface');
    const preview=frame?.cloneNode(true) as HTMLElement|undefined;
    const style=(d:Record<string,string>)=>({borderWidth:Number(d.borderWidth),borderColor:d.borderColor!.slice(1).toUpperCase(),effect:d.effect,
      grayscale:d.grayscale==='true',brightness:Number(d.brightness),contrast:Number(d.contrast),transparency:Number(d.transparency)});
    openWordSettings(tools,anchor,title,[
      {name:['填充与线条','Fill and line'],fields:[
        unit('borderWidth',['边框宽度（磅）','Border width (pt)'],numeric(original.borderWidth),0,96),
        {key:'borderColor',title:['边框颜色','Border color'],value:'#'+(original.borderColor||'40576A'),type:'color'},
      ]},
      {name:['效果','Effects'],fields:[
        {key:'effect',title:['效果','Effect'],value:original.effect??'none',options:opt(['none','无','None'],['shadow','外阴影','Outer shadow'],['glow','发光','Glow'])},
      ]},
      {name:['图片','Picture'],fields:[
        {...unit('transparency',['透明度（%）','Transparency (%)'],numeric(original.transparency),0,100),step:.001},
        flag('grayscale',['灰度','Grayscale'],!!original.grayscale),
        unit('brightness',['亮度（%）','Brightness (%)'],numeric(original.brightness),-100,100),
        unit('contrast',['对比度（%）','Contrast (%)'],numeric(original.contrast),-100,100),
      ]},
    ],(d,dirty)=>{
      if (!dirty.size) return;
      if (dirty.has('borderColor')&&!Number(d.borderWidth)) throw new Error(tools.label(['请先指定边框宽度','Set a border width first']));
      if (dirty.has('borderColor')||dirty.has('borderWidth')) {dirty.add('borderColor');dirty.add('borderWidth')}
      if (dirty.has('brightness')||dirty.has('contrast')) {dirty.add('brightness');dirty.add('contrast')}
      return {kind:'word.setImageProperties',drawingId:id,pictureStyle:Object.fromEntries(Object.entries(style(d)).filter(([key])=>dirty.has(key)))};
    },(node,d)=>{
      if (!preview) return;
      Object.assign(preview.style,{display:'block',position:'relative',inset:'auto',margin:'6px auto',height:'90px',
        aspectRatio:numeric(picture.width)+'/'+numeric(picture.height),maxWidth:'90%'});
      node.replaceChildren(preview);
      paintPictureStyle(preview,style(d));
      if (frame) paintPictureStyle(frame,style(d));
    },()=>{if(frame?.isConnected) paintPictureStyle(frame,original)});
  },{disabled:readOnly||!picture.inParagraph});
}
