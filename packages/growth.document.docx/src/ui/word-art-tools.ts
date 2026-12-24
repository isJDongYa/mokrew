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
import type { WordTools } from './word-tools.js';
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { glyphDefaults } from '@mokrew/document/drawing/glyph-defaults';
import { renderWordArt } from '@mokrew/document/ui/word-art';
import { wordArtEffects, wordArtPresets } from '@mokrew/docx-shared/word-art';
import { element, input } from '@mokrew/workbench/ui/elements';
import { omitUndefined, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordWorkbench } from './word-workbench.js';
import { wordSplitButton } from './word-split-button.js';

const transforms:Record<typeof wordArtPresets[number],Caption>={
  textArchUp:['上弧','Arch up'],textArchDown:['下弧','Arch down'],textWave1:['波浪','Wave'],
};
const presets:readonly OfficeOption[]=wordArtPresets.map(key=>[key,transforms[key]]);
const swatches:readonly OfficeOption[]=[
  ['#155982',['深蓝','Ocean blue']],['#b43342',['红色','Red']],['#187168',['青绿','Teal']],
  ['#74479d',['紫色','Purple']],['#ad6313',['金色','Gold']],
];
export function wordTextEffects(paint:(label:Caption,format:Fields)=>ReturnType<WordTools['item']>,tools:WordTools,disabled:boolean) {
  const branch=(title:Caption,children:ReturnType<typeof paint>[])=>({
    label:tools.label(title),children,disabled,hoverOpen:true,run:()=>{},
  });
  const {glyphGlow,glyphReflection,glyphShadow}=glyphDefaults;
  return [
    branch(['艺术字','WordArt'],swatches.map(([color,label],i)=>{
      const effect=itemAt(['outlineShadow','reflection','shadow','outline','glow'], i);
      return paint(label,{glyphShadow:false,glyphGlow:false,glyphReflection:false,glyphDepth:false,
        glyphOutline:null,glyphFill:color,...wordArtEffects(effect,color)});
    })),
    branch(['阴影','Shadow'],[
      paint(['无阴影','No shadow'],{glyphShadow:false}),
      paint(['右下阴影','Bottom right'],{glyphShadow}),
      paint(['左下阴影','Bottom left'],{glyphShadow:{...glyphShadow,direction:135}}),
      paint(['向右偏移','Offset right'],{glyphShadow:{...glyphShadow,direction:0,distance:4,blur:1}}),
      paint(['向上偏移','Offset top'],{glyphShadow:{...glyphShadow,direction:270,distance:3,blur:1}}),
    ]),
    branch(['倒影','Reflection'],[
      paint(['无倒影','No reflection'],{glyphReflection:false}),
      paint(['紧密倒影','Tight reflection'],{glyphReflection}),
      paint(['半倒影','Half reflection'],{glyphReflection:{...glyphReflection,distance:2,extent:.5}}),
      paint(['完整倒影','Full reflection'],{glyphReflection:{...glyphReflection,distance:4,extent:1}}),
    ]),
    branch(['发光','Glow'],[
      paint(['无发光','No glow'],{glyphGlow:false}),
      ...swatches.slice(0,4).flatMap(([color,label])=>[3,7].map(radius=>paint(
        [label[0]+' '+radius+' 磅',label[1]+' '+radius+' pt'],{glyphGlow:{...glyphGlow,color,radius}}))),
    ]),
  ];
}

const effects:readonly OfficeOption[]=[
  ['plain',['实色','Solid']],['outline',['空心描边','Outline only']],['reflection',['倒影','Reflection']],
  ['outlineShadow',['轮廓与阴影','Outline and shadow']],['shadow',['阴影','Shadow']],['glow',['发光','Glow']],
];
const insertFields:OfficeField[]=[
  {id:'text',label:['艺术字正文','WordArt text']},
  {id:'preset',label:['形态','Transform'],options:presets,value:itemAt(presets, 0)[0]},
  {id:'color',label:['文字颜色','Text color'],type:'color',value:itemAt(swatches, 0)[0]},
  {id:'effect',label:['文字效果','Text effects'],options:effects,value:'plain'},
];

function insertion(tools:WordTools,values:Record<string,string>):WordCommand<'word.insertWordArt'>{
  if(!values.text?.trim())throw new Error(tools.label(['请输入艺术字正文','Enter WordArt text']));
  const {text,preset=itemAt(presets,0)[0],color=itemAt(swatches,0)[0],effect}=values;
  return {kind:'word.insertWordArt',text,preset,color,...(effect && effect!=='plain'?{effect}:{}),name:tools.label(['艺术字','WordArt'])};
}

function artPreview(tools:WordTools,source?:Fields){
  return (form:HTMLFormElement,read:()=>Record<string,string>)=>{
    form.classList.add('word-art-form');
    const preview=element('div','word-art-preview');
    preview.setAttribute('aria-label',tools.label(['变形预览','Transform preview']));
    form.insertBefore(preview,form.querySelector('button[type=submit]'));
    const update=()=>{
      const values=read(),color=values.color ?? '#125a7c';
      const effect=source?source:wordArtEffects(values.effect ?? '',color);
      const outline=object(source?.glyphOutline);
      const run={bold:true,fontFamily:'Arial',...effect,text:values.text||tools.label(['艺术字','WordArt']),color,
        ...(source?.glyphFill==='none' && outline.width?{glyphOutline:{...outline,color}}:{})};
      const art=renderWordArt({wordArtPreset:values.preset,paragraphs:[{runs:[run]}]},280,90);
      if(art)preview.replaceChildren(art);
      for(const button of form.querySelectorAll<HTMLButtonElement>('[data-art-effect]')){
        button.setAttribute('aria-pressed',String(button.dataset.artColor===color && button.dataset.artEffect===values.effect));
      }
    };
    if(!source){
      const color=form.querySelector<HTMLInputElement>('input[type=color]');
      if (!color) return;
      const effect=form.querySelector<HTMLSelectElement>('select[aria-label="'+tools.label(['文字效果','Text effects'])+'"]');
      if (!effect) return;
      const gallery=element('div','word-art-presets');
      gallery.setAttribute('role','group');gallery.setAttribute('aria-label',tools.label(['艺术字预设','WordArt presets']));
      const search=input(tools.label(['搜索艺术字','Search WordArt']),'','search');
      search.placeholder=tools.label(['搜索本机预设','Search local presets']);
      const empty=element('div','word-art-empty',tools.label(['没有匹配的本机预设','No matching local presets']));
      empty.setAttribute('role','status');
      for(const [key,caption] of effects.slice(0,4)){
        for(const [hex,name] of swatches){
          const button=element('button','word-art-swatch','A');
          button.type='button';
          button.dataset.artColor=hex;button.dataset.artEffect=key;
          button.title=tools.label(name)+' · '+tools.label(caption);
          button.setAttribute('aria-label',button.title);
          button.style.setProperty('--art-color',hex);
          button.addEventListener('click',()=>{
            color.value=hex;effect.value=key;update();
            form.querySelector<HTMLInputElement>('input[type=text]')?.focus();
          });
          gallery.append(button);
        }
      }
      search.addEventListener('input',()=>{
        const query=search.value.trim().toLocaleLowerCase();
        for(const button of gallery.querySelectorAll('button'))button.hidden=!button.title.toLocaleLowerCase().includes(query);
        empty.hidden=!!gallery.querySelector('button:not([hidden])');
      });
      search.addEventListener('keydown',event=>{
        if(event.key==='Enter'){event.preventDefault();gallery.querySelector<HTMLButtonElement>('button:not([hidden])')?.focus()}
      });
      empty.hidden=true;
      form.insertBefore(gallery,preview);form.insertBefore(search,preview);form.insertBefore(empty,preview);
    }
    update();form.addEventListener('input',update);form.addEventListener('change',update);
    return undefined;
  };
}

export function wordInsertArtTool(view:WordWorkbench,disabled:boolean,afterParagraphId:string){
  const {tools}=view;
  const main=tools.primary(tools.form(['插入艺术字','Insert WordArt'],'type',insertFields,disabled?undefined:
    values=>({...insertion(tools,values),...(afterParagraphId?{afterParagraphId}:{})}),'position',artPreview(tools)));
  const arrow=tools.action(['艺术字预设','WordArt presets'],'chevron-down',()=>main.click(),{compact:true,disabled});
  return wordSplitButton(main,arrow);
}

export function wordPlaceArtTool(view:WordWorkbench,disabled:boolean,place:(vertical?:boolean,drawing?:WordCommand<'word.insertWordArt'>)=>void){
  const {tools}=view;
  return tools.action(['放置艺术字','Place WordArt'],'type',anchor=>{
    tools.app.form(anchor.getBoundingClientRect(),insertFields.map(field=>omitUndefined({...field,label:tools.label(field.label),
      options:field.options?.map(([value,label])=>({value,label:tools.label(label)}))})),
      values=>place(false,insertion(tools,values)),tools.label(['在页面上绘制','Draw on page']),artPreview(tools));
  },{disabled});
}

export function canEditWordArt(drawing:Fields|undefined,readOnly:boolean) {
  const box=object(drawing?.box);
  return !readOnly && !!stringValue(drawing?.drawingId) && !!box.wordArtPreset && box.simple===true;
}

export function wordArtRibbon(view: WordWorkbench, drawing: Fields, readOnly: boolean): OfficeTab {
  const { tools } = view;
  const box = object(drawing.box);
  const drawingId = stringValue(drawing.drawingId);
  const paragraph=records(box.paragraphs)[0];
  const value = stringValue(paragraph?.text);
  const preset=stringValue(box.wordArtPreset);
  const color=stringValue(records(paragraph?.runs)[0]?.color).toLowerCase() || '#125a7c';
  const tab = tools.tab('word-text-box', ['艺术字格式', 'WordArt format'],
    tools.group(['文本', 'Text'], tools.form(['编辑艺术字', 'Edit WordArt text'], 'square-pen',
      [{ id: 'text', label: ['艺术字正文', 'WordArt text'], value },
       { id: 'preset', label: ['形态','Transform'],options:presets,value:preset },
       { id: 'color', label: ['文字颜色','Text color'],type:'color',value:color }],
      canEditWordArt(drawing,readOnly)
        ? values => ({ kind: 'word.setTextBoxText', drawingId,text:values.text,
          ...(values.preset!==preset ? {preset:values.preset} : {}),
          ...(values.color!==color ? {color:values.color} : {}) }) : undefined,'position',artPreview(tools,records(paragraph?.runs)[0]))));
  return { ...tab, contextual: true };
}
