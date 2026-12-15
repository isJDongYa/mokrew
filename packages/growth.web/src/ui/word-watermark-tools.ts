import {flag, openWordSettings, opt, unit} from './word-settings.js';
import { records } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const pictureTypes = ['png','jpeg','jpg','gif'];
const textLabel = ['文字水印','Text watermark'] as const;
const imageLabel = ['图片水印','Picture watermark'] as const;
const all = ['整个文档','Entire document'] as const;
const current = ['当前节','Current section'] as const;

export function wordWatermarkTools(view: OfficeView, section: Fields | undefined, id: string, editable: boolean): HTMLElement[] {
  const tools = view.tools;
  const canRemove = editable && id && records(section?.headers).some(item=>records(item.watermarks).length);
  const pickPicture = (anchor: HTMLElement, scope?: string, customize=false) => view.file(imageLabel, anchor, pictureTypes, async file => {
    const sample = new Image();
    sample.src = 'data:' + file.mime + ';base64,' + file.base64;
    await sample.decode();
    const scale = Math.min(.75,300/sample.naturalWidth,240/sample.naturalHeight);
    const pictureCommand=(size:number,opacity:number,washout:boolean,target?:string)=>{
      const factor=size===0?scale:size*.75/100;
      const width=sample.naturalWidth*factor,height=sample.naturalHeight*factor;
      if (Math.max(width,height)>720)
        throw new Error(tools.label(['水印超过 720 磅，请缩小比例或使用自动。','Watermark exceeds 720 pt. Reduce the scale or use Auto.']));
      return {kind:'word.setSectionWatermark',watermark:'picture',...(target?{sectionId:target}:{}),
        fileName:file.name,mimeType:file.mime,base64:file.base64,width,height,opacity,washout};
    };
    if (!customize) {await tools.dispatch(pictureCommand(0,28,false,scope));return}
    const heading=['设置图片水印','Customize picture watermark'] as const;
    openWordSettings(tools,anchor,heading,[{name:heading,fields:[
      {key:'watermarkScale',title:['缩放比例','Scale'],value:'0',options:opt(['0','自动','Auto'],
        ...[10,25,50,75,100,125,150,200].map((n):[string,string,string]=>[String(n),n+'%',n+'%']))},
      flag('washout',['冲蚀','Washout'],true),
      unit('watermarkOpacity',['不透明度（%）','Opacity (%)'],100,1,100),
      {key:'watermarkScope',title:['应用范围','Apply to'],value:'entire',options:[['entire',all],...(id?[['section',current] as const]:[])]},
    ]}],d=>pictureCommand(Number(d.watermarkScale),Number(d.watermarkOpacity),d.washout==='true',d.watermarkScope==='section'?id:undefined),
      (preview,d)=>{
        const factor=Number(d.watermarkScale)*.75/100||scale;
        sample.style.filter=d.washout==='true'?'contrast(30%) brightness(150%)':'';
        sample.style.opacity=String(Number(d.watermarkOpacity)/100);
        sample.style.maxWidth='95%';
        sample.style.maxHeight='110px';
        const label=Math.round(sample.naturalWidth*factor)+' × '+Math.round(sample.naturalHeight*factor)+' pt';
        preview.replaceChildren(sample,label);
      });
  });
  const picture = tools.action(imageLabel,'image',anchor => tools.app.popups.menu(anchor,
    [...([[undefined,all],[id,current]] as const).filter(([scope])=>scope !== '').map(([scope, label])=>({
      label:tools.label(label),run:()=>pickPicture(anchor,scope),
    })),{label:tools.label(['设置图片水印','Customize picture watermark']),separated:true,run:()=>pickPicture(anchor,undefined,true)}]),{disabled:!editable});
  return [
    tools.form(textLabel,'type',[
      {id:'text',label:['水印文字','Watermark text'],value:''},
      {id:'color',label:['水印颜色','Watermark color'],type:'color',value:'#526578'},
      {id:'opacity',label:['不透明度（%）','Opacity (%)'],type:'number',value:'28'},
      {id:'rotation',label:['旋转角度（°）','Rotation (°)'],type:'number',value:'-35'},
      {id:'scope',label:['应用范围','Apply to'],value:'entire',options:[['entire',all],...(id ? [['section',current] as const] : [])]},
    ],editable ? values=>({
      kind:'word.setSectionWatermark',watermark:'text',text:values.text,color:values.color,
      opacity:Number(values.opacity),rotation:Number(values.rotation),...(values.scope==='section' && id ? {sectionId:id} : {}),
    }) : undefined),
    picture,
    tools.command(['移除本节水印','Remove section watermark'],'eraser',canRemove
      ? {kind:'word.setSectionWatermark',sectionId:id,watermark:'remove'} : undefined),
  ];
}
