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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import type { WordWorkbench, WordSelection } from './word-workbench.js';
import { wordMenuBranch } from './word-native-menu.js';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, object, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import { wordTableMergeTarget } from './word-table-tools.js';
import { isWordTableBorderPreset, wordTableBorderCommands, type WordTablePen } from './word-table-border-panel.js';
import { openWordSurfaceBorders, type SurfaceTarget } from './word-borders.js';
import { changes } from './word-settings.js';
import { wordColorPicker, wordShadingColor } from './word-color-picker.js';
import { wordSplitButton } from './word-split-button.js';

const positions = [
  ['bottom',['下框线','Bottom border']],['top',['上框线','Top border']],
  ['left',['左框线','Left border']],['right',['右框线','Right border']],
  ['none',['无框线','No borders']],['all',['所有框线','All borders']],
  ['box',['外侧框线','Outside borders']],['inside',['内部框线','Inside borders']],
  ['insideHorizontal',['内部横框线','Inside horizontal borders']],['insideVertical',['内部竖框线','Inside vertical borders']],
] as const;
type Choice = { side:string; stroke:Fields; shading:Fields|null };
const choices=new WeakMap<WordTools,Choice>();
export function wordParagraphPaint(view:WordWorkbench,word:Fields,paragraphs:Fields[],allowed:boolean,
  command:(properties:Fields)=>WordRibbonCommand|undefined,target:WordSelection,pen?:WordTablePen,
  text?:{format:Fields;patch:(values:Fields)=>WordRibbonCommand|undefined}) {
  const tools=view.tools;
  const choice:Choice=choices.get(tools)??{side:'bottom',stroke:{style:'single',size:.5,space:2,color:'#000000'},
    shading:{pattern:'clear',fill:'#FFFF00'}};
  choices.set(tools,choice);
  const ids=paragraphs.map(p=>stringValue(p.id));
  const enable=allowed && !!ids.length;
  const table=target.table,range=target.cellRange;
  const cells=!table||!pen?[]:range && range.startCellId!==range.endCellId
    ? wordTableMergeTarget(target)?.cells??[] : target.cell?[target.cell]:[];
  const cellMode=!!(table && target.cell);
  const tableInk=()=>pen?.border??{style:'single',size:.5,color:'#000000'};
  const cellCommands=(side:string)=>{
    const preset=side==='box'?'outside':side;
    return table && isWordTableBorderPreset(preset)?wordTableBorderCommands(table,cells,preset,tableInk()):[];
  };
  const usable=(side:string)=>cellMode ? !!cells.length && (!side.startsWith('inside')||!!cellCommands(side).length)
    : enable && (!side.startsWith('inside') || side!=='insideVertical' && ids.length>1);
  function more(anchor:HTMLElement) {
    const targets:SurfaceTarget[]=[];
    if(enable)targets.push({id:'paragraph',name:['段落','Paragraph'],source:object(paragraphs[0]?.paragraphFormat),apply:command});
    if (text) {
      const first=object(text.format.border);
      const edge=first.style?{...first,size:first.width}:undefined;
      targets.push({id:'text',name:['文字','Text'],source:{shading:text.format.shading,
        borders:edge?Object.fromEntries(outside.map(side=>[side,edge])):{}},
        apply:props=>{
          const stroke=object(object(props.borders).top);
          return text.patch({...(props.shading?{shading:props.shading}:{}),
            ...(props.borders?{border:stroke.style==='nil'?null:{style:stroke.style,color:stroke.color,width:stroke.size,space:Number(first.space??0)}}:{})});
        }});
    }
    if (table && cells.length) {
      targets.push({id:'table',name:['表格','Table'],source:itemAt(cells, 0),apply:props=>{
        const commands: WordDocumentEditCommand[]=[];
        for(const [side,edge] of Object.entries(object(props.borders))) {
          if(!isWordTableBorderPreset(side))continue;
          const ink=object(edge);
          commands.push(...wordTableBorderCommands(table,cells,side,
            {style:stringValue(ink.style),color:stringValue(ink.color),size:Number(ink.size??.5)}));
        }
        if (props.shading)for(const c of cells)commands.push({kind:'word.setTableCellProperties' as const,tableId:stringValue(table.id),
          cellId:stringValue(c.id),properties:{shading:props.shading}});
        return commands.length?changes(commands):undefined;
      }});
    }
    openWordSurfaceBorders(tools,anchor,targets,cellMode?'table':'paragraph',view.holdWordColorTarget?.());
  }
  function dispatch(properties:Fields) {
    const action=enable && command(properties);
    if (action) tools.app.act(()=>tools.dispatch(action));
  }
  const apply=tools.action(['应用段落底纹','Apply paragraph shading'],'paint-bucket',()=>{
    dispatch({shading:choice.shading});
  },{compact:true,disabled:!enable});
  apply.classList.add('office-color');
  apply.style.setProperty('--office-swatch',solidColor(choice.shading?.fill)||'transparent');
  const shadeOptions=wordColorPicker(tools,word,object(object(paragraphs[0]?.paragraphFormat).shading).fill,
    enable ? value=>{
      choice.shading=wordShadingColor(value);
      dispatch({shading:choice.shading});
    } : undefined,color=>view.previewWordParagraphSurface?.(ids,color?{shading:{pattern:'clear',fill:color}}:undefined),
    view.holdWordColorTarget,true,'paragraph');

  const outside=['top','bottom','left','right'];
  const edges=(side:string)=>side==='all'?[...outside,'between']:side==='box'?outside:
    side.startsWith('inside')?['between']:
    side==='none'?[...outside,'between','bar']:[side];
  function active(side:string) {
    if(cellMode)return false;
    return paragraphs.length>0 && paragraphs.every(p=>{
      const borders=object(object(p.paragraphFormat).borders);
      return edges(side).every(key=>{
        const style=stringValue(object(borders[key]).style);
        return (style==='' || style==='none' || style==='nil')===(side==='none');
      });
    });
  }
  function border(side:string) {
    const stroke=side==='none' || active(side) ? {style:'nil'} : choice.stroke;
    return {borders:Object.fromEntries(edges(side).map(key=>[key,stroke]))};
  }
  const run=(side:string)=>{
    if(!usable(side))return;
    choice.side=side;
    if(cellMode){
      const edits=cellCommands(side);
      if(edits.length)tools.app.act(()=>tools.dispatch(changes(edits)));
    }else dispatch(border(side));
  };
  const quick=tools.action(['应用段落边框','Apply paragraph borders'],'square',()=>run(choice.side),
    {disabled:!usable(choice.side),compact:true,pressed:active(choice.side)});
  const current=positions.find(([id])=>id===choice.side)?.[1];
  if(current) quick.setAttribute('aria-description',tools.label(current));
  const item=(side:string,title:Caption)=>({
    label:tools.label(title),checked:active(side),disabled:!usable(side),separated:side==='none',
    ...(cellMode ? {} : {preview:(on:boolean)=>view.previewWordParagraphSurface?.(ids,on?border(side):undefined)}),
    sample:()=>{
      const box=element('span');
      box.setAttribute('aria-hidden','true');
      box.style.cssText='inline-size:15px;block-size:13px;border:1px dotted var(--line);margin-inline-start:auto';
      for(const edge of edges(side)) {
        if(side==='none') break;
        if(edge==='between') {
          const h='linear-gradient(currentColor,currentColor) center / 100% 1px no-repeat';
          const v='linear-gradient(currentColor,currentColor) center / 1px 100% no-repeat';
          box.style.background=side==='insideVertical'?v:side==='insideHorizontal'?h:h+','+v;
        }
        else box.style.setProperty('border-'+edge,'1px solid currentColor');
      }
      return box;
    },
    run:()=>run(side),
  });
  const menu:HTMLButtonElement=tools.menu(['段落边框选项','Paragraph border options'],'square',(cellMode?cells.length:enable)?[
    ...positions.map(([id,title])=>item(id,title)),
    {label:tools.label(['边框和底纹…','Borders and shading…']),separated:true,run:()=>more(menu)},
  ]:[],true);
  wordMenuBranch(menu,(section,activate)=>[
    {section,group:tools.label(['段落','Paragraph']),label:tools.label(['段落边框选项','Paragraph border options']),run:()=>activate(menu)},
    {section,label:tools.label(['边框和底纹…','Borders and shading…']),run:()=>more(menu)},
  ]);
  return {
    shading:wordSplitButton(apply,shadeOptions),borders:wordSplitButton(quick,menu),
    rememberShading:(value:Fields)=>{choice.shading=value.shading===null?null:object(value.shading);return value},
    rememberBorder:(side:string,value:Fields)=>{
      choice.side=side;
      const stroke=object(Object.values(object(value.borders))[0]);
      if (stroke.style && stroke.style!=='nil') choice.stroke=stroke;
      return value;
    },
  };
}
