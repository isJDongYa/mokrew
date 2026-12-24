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
import type { WordWorkbench } from './word-workbench.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import {flag, openWordSettings, opt, unit} from './word-settings.js';
import { records } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const pictureTypes = ['png','jpeg','jpg','gif'];
const textLabel = ['文字水印','Text watermark'] as const;
const imageLabel = ['图片水印','Picture watermark'] as const;
const all = ['整个文档','Entire document'] as const;
const current = ['当前节','Current section'] as const;

export function wordWatermarkTools(view: WordWorkbench, section: Fields | undefined, id: string, editable: boolean, sections:Fields[]) {
  const tools = view.tools;
  const canRemove = editable && id && records(section?.headers).some(item=>records(item.watermarks).length);
  const pickPicture = (anchor: HTMLElement, scope?: string, customize=false) => view.file(imageLabel, anchor, pictureTypes, async file => {
    const mimeType=file.mime;
    if(mimeType!=='image/png' && mimeType!=='image/jpeg' && mimeType!=='image/gif') {
      throw new Error(tools.label(['不支持的图片格式', 'Unsupported picture format']));
    }
    const sample = new Image();
    sample.src = 'data:' + file.mime + ';base64,' + file.base64;
    await sample.decode();
    const scale = Math.min(.75,300/sample.naturalWidth,240/sample.naturalHeight);
    const pictureCommand=(size:number,opacity:number,washout:boolean,target?:string):WordCommand<'word.setSectionWatermark'>=>{
      const factor=size===0?scale:size*.75/100;
      const width=sample.naturalWidth*factor,height=sample.naturalHeight*factor;
      if (Math.max(width,height)>720)
        throw new Error(tools.label(['水印超过 720 磅，请缩小比例或使用自动。','Watermark exceeds 720 pt. Reduce the scale or use Auto.']));
      return {kind:'word.setSectionWatermark' as const,watermark:'picture' as const,...(target?{sectionId:target}:{}),
        fileName:file.name,mimeType,base64:file.base64,width,height,opacity,washout};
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
  const galleryLabel=['水印','Watermark'] as const;
  const marks=sections.flatMap(s=>records(s.headers).flatMap(h=>records(h.watermarks)));
  const open=(anchor:HTMLElement)=>{
    if(!editable)return;
    const panel=element('div','menu word-watermark-menu');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(galleryLabel));
    const close=()=>tools.app.popups.close();
    const apply=(command:Omit<Extract<WordCommand<'word.setSectionWatermark'>,{watermark:'text'}>,'kind'>|{watermark:'remove'})=>{close();void tools.dispatch({kind:'word.setSectionWatermark',...command})};
    const customize=()=>{
      close();
      openWordSettings(tools,anchor,textLabel,[{name:textLabel,fields:[
        {key:'text',title:['水印文字','Watermark text'],value:''},
        {key:'color',title:['水印颜色','Watermark color'],type:'color',value:'#526578'},
        unit('opacity',['不透明度（%）','Opacity (%)'],28,1,100),
        unit('rotation',['旋转角度（°）','Rotation (°)'],-35,-180,180),
        {key:'scope',title:['应用范围','Apply to'],value:'entire',options:[['entire',all],...(id?[['section',current] as const]:[])]},
      ]}],values=>{
        const text=values.text?.trim() ?? '';
        if(!text||Array.from(text).length>90)throw new Error(tools.label(['请输入 1 至 90 个字符。','Enter 1 to 90 characters.']));
        return {kind:'word.setSectionWatermark' as const,watermark:'text',text,color:values.color??'#526578',
          opacity:Number(values.opacity),rotation:Number(values.rotation),...(values.scope==='section' && id?{sectionId:id}:{})};
      },(preview,values)=>{
        const sample=element('span','word-watermark-text-sample',values.text||tools.label(textLabel));
        sample.style.color=values.color ?? '';
        sample.style.opacity=String(Number(values.opacity)/100);
        sample.style.transform='rotate('+Number(values.rotation)+'deg)';
        const paper=element('span','word-background-sample');paper.append(sample);
        preview.replaceChildren(paper);
      });
    };
    const add=button(tools.label(['点击添加','Click to add']),customize,undefined,'word-create-watermark');
    add.prepend(element('span','','＋'));
    const tiles=element('div','word-watermark-tiles');
    const presets=[
      [['保密','Confidential'],-35], [['严禁复制','Do not copy'],-35], [['原件','Original'],0],
      [['样本','Sample'],0], [['绝密','Top secret'],-35], [['紧急','Urgent'],0],
    ] as const;
    for(const [label,rotation] of presets){
      const text=tools.label(label);
      const tile=button(text,()=>apply({watermark:'text',text,rotation,opacity:28,color:'#526578'}));
      const glyph=element('span','',text);
      glyph.style.transform='rotate('+rotation+'deg)';
      tile.replaceChildren(glyph);tile.dataset.wordWatermarkPreset=text;
      tile.setAttribute('aria-pressed',String(marks.some(m=>m.text===text&&m.rotation===rotation)));
      tiles.append(tile);
    }
    const commands=element('div','word-watermark-commands');
    const insert=element('div','word-watermark-insert');
    insert.hidden=true;
    const custom=button(tools.label(['插入水印…','Insert watermark…']),()=>{
      insert.hidden=!insert.hidden;
      custom.setAttribute('aria-expanded',String(!insert.hidden));
      if(!insert.hidden)insert.querySelector('button')?.focus();
    });
    custom.setAttribute('aria-expanded','false');
    insert.append(button(tools.label(textLabel),customize),
      button(tools.label(imageLabel),()=>{close();pickPicture(anchor,undefined,true)}));
    const remove=button(tools.label(['删除文档中的水印','Remove document watermarks']),()=>apply({watermark:'remove'}));
    remove.disabled=!marks.length;
    commands.append(custom,insert,remove);
    panel.append(element('strong','',tools.label(['自定义水印','Custom watermark'])),add,
      element('strong','',tools.label(['预设','Presets'])),tiles,commands);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom');
  };
  const trigger=tools.action(galleryLabel,'stamp',open,{disabled:!editable});
  trigger.setAttribute('aria-haspopup','dialog');
  const controls=()=>[tools.primary(trigger),
    tools.form(textLabel,'type',[
      {id:'text',label:['水印文字','Watermark text'],value:''},
      {id:'color',label:['水印颜色','Watermark color'],type:'color',value:'#526578'},
      {id:'opacity',label:['不透明度（%）','Opacity (%)'],type:'number',value:'28'},
      {id:'rotation',label:['旋转角度（°）','Rotation (°)'],type:'number',value:'-35'},
      {id:'scope',label:['应用范围','Apply to'],value:'entire',options:[['entire',all],...(id ? [['section',current] as const] : [])]},
    ],editable ? values=>({
      kind:'word.setSectionWatermark',watermark:'text',text:values.text,color:values.color??'#526578',
      opacity:Number(values.opacity),rotation:Number(values.rotation),...(values.scope==='section' && id ? {sectionId:id} : {}),
    }) : undefined),
    picture,
    tools.command(['移除本节水印','Remove section watermark'],'eraser',canRemove
      ? {kind:'word.setSectionWatermark',sectionId:id,watermark:'remove'} : undefined),
  ];
  return {open,controls};
}
