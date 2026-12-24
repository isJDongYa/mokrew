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
import type { WordDocumentEditCommand, WordShadingEdit } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { element } from '@mokrew/workbench/ui/elements';
import type { WordSelection } from './word-workbench.js';
import { itemAt, type Fields, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { wordTableMergeTarget } from './word-table-tools.js';
import { isWordTableBorderPreset, wordTableBorderCommands, type WordTablePen } from './word-table-border-panel.js';
import { wordColorPalette, wordShadingColor } from './word-color-picker.js';
import { openWordSurfaceBorders, type SurfaceTarget } from './word-borders.js';
import { changes } from './word-settings.js';
import { wordSplitButton } from './word-split-button.js';

type Preset=Parameters<typeof wordTableBorderCommands>[2];
type Stroke=NonNullable<WordTablePen['border']>;
const fills=new WeakMap<WordTablePen,WordShadingEdit|null>();
const presets:readonly [Preset,Caption][]=[
  ['bottom',['下框线','Bottom border']],['top',['上框线','Top border']],
  ['left',['左框线','Left border']],['right',['右框线','Right border']],
  ['none',['无框线','No borders']],['all',['所有框线','All borders']],
  ['outside',['外侧框线','Outside borders']],['inside',['内部框线','Inside borders']],
  ['insideHorizontal',['内部横框线','Inside horizontal borders']],['insideVertical',['内部竖框线','Inside vertical borders']],
];
const strokes:readonly [string,Caption][]=[
  ['single',['实线','Solid']],['dotted',['点线','Dotted']],['dashed',['虚线','Dashed']],
  ['dotDash',['点划线','Dot dash']],['dotDotDash',['双点划线','Dot dot dash']],
  ['double',['双线','Double']],['triple',['三线','Triple']],
  ['thinThickSmallGap',['细粗线（小间距）','Thin thick, small gap']],['thickThinSmallGap',['粗细线（小间距）','Thick thin, small gap']],
  ['thinThickMediumGap',['细粗线（中间距）','Thin thick, medium gap']],['thickThinMediumGap',['粗细线（中间距）','Thick thin, medium gap']],
  ['thinThickLargeGap',['细粗线（大间距）','Thin thick, large gap']],['thickThinLargeGap',['粗细线（大间距）','Thick thin, large gap']],
];
const widths=[.25,.5,.75,1,1.5,2.25,3,4.5,6];
function selection(target:WordSelection){
  const range=target.cellRange;
  return range&&range.startCellId!==range.endCellId?wordTableMergeTarget(target)?.cells??[]:target.cell?[target.cell]:[];
}
const fillCommands=(table:Fields,cells:Fields[],shading:WordShadingEdit|null)=>cells.map(c=>({
  kind:'word.setTableCellProperties' as const,tableId:stringValue(table.id),cellId:stringValue(c.id),properties:{shading},
}));

export function openWordCellBorders(tools:WordTools,target:WordSelection,anchor:HTMLElement,restore?:()=>void) {
  const table=target.table,cells=selection(target);
  if(!table||!cells.length)return;
  const scope=(id:'cell'|'table',name:Caption,source:Fields,options:Fields[]):SurfaceTarget=>({
    id,name,source,apply:properties=>{
      const commands:WordDocumentEditCommand[]=[];
      for(const [side,value] of Object.entries(object(properties.borders))){
        if(!isWordTableBorderPreset(side))continue;
        const edge=object(value);
        commands.push(...wordTableBorderCommands(table,options,side,
          {style:stringValue(edge.style),size:Number(edge.size??.5),color:solidColor(edge.color)||'auto'}));
      }
      if(properties.shading)commands.push(...fillCommands(table,options,object(properties.shading)));
      return commands.length?changes(commands):undefined;
    },
  });
  const cell=itemAt(cells, 0);
  const source={...cell,borders:{...object(cell.tableStyleBorders),...object(cell.borders)}};
  openWordSurfaceBorders(tools,anchor,[scope('cell',['单元格','Cell'],source,cells),
    scope('table',['表格','Table'],table,records(table.rows).flatMap(r=>records(r.cells)).filter(c=>c.verticalMerge!=='continue'))],
    'cell',restore);
}
function sample(stroke:Stroke) {
  const line=element('span');
  line.setAttribute('aria-hidden','true');
  line.dataset.wordPenSample=stroke.style;
  line.style.cssText='display:block;margin-inline-start:auto;width:80px;flex:none';
  line.style.color=solidColor(stroke.color)||'currentColor';
  const w=Math.max(.75,stroke.size*4/3);
  const style=stroke.style;
  if(style==='triple'||/^(thinThick|thickThin)/u.test(style)){
    const ordered=style==='triple'?[1,1,1]:style.startsWith('thin')?[1,2]:[2,1];
    const gap=style.endsWith('LargeGap')?3:style.endsWith('MediumGap')?2:1;
    line.style.cssText+=';display:grid;gap:'+gap+'px';
    for(const weight of ordered){
      const layer=element('i');
      layer.style.cssText='height:'+Math.max(1,w/2*weight)+'px;background:currentColor';
      line.append(layer);
    }
  }else if(style==='dotDash'||style==='dotDotDash'){
    line.style.height=w+'px';
    line.style.background='repeating-linear-gradient(to right,currentColor 0 5px,transparent 5px 7px,currentColor 7px 8px,transparent 8px 10px'+
      (style==='dotDotDash'?',currentColor 10px 11px,transparent 11px 13px':'')+')';
  }else{
    line.style.borderTop=Math.max(style==='double'?3:w,w)+'px '+(style==='single'?'solid':style)+' currentColor';
  }
  return line;
}
export function wordTablePaintButtons(tools:WordTools,target:WordSelection,word:Fields,pen:WordTablePen|undefined,compact=false) {
  const table=target.table,cells=selection(target);
  const enabled=!!table&&!!pen&&cells.length>0;
  const dispatch=(commands:WordDocumentEditCommand[])=>{
    if(!enabled||!commands.length)return;
    if(compact)tools.app.popups.closeAll();
    tools.app.act(()=>tools.dispatch(changes(commands)));
  };
  const fill=()=>!pen?null:fills.has(pen)?fills.get(pen) ?? null:{pattern:'clear',fill:'#FFFF00'};
  const paint=()=>{if(table)dispatch(fillCommands(table,cells,fill()))};
  const fillPalette=wordColorPalette(tools,word,object(cells[0]?.shading).fill,choice=>{
    if(pen)fills.set(pen,wordShadingColor(choice));
    paint();
  },undefined,undefined,'table');
  const bucket=tools.action(['底纹','Shading'],'paint-bucket',paint,{compact,disabled:!enabled});
  bucket.classList.add('office-color');
  bucket.style.setProperty('--office-swatch',solidColor(fill()?.fill)||'transparent');
  const fillOptions=tools.action(fillPalette.option,'chevron-down',fillPalette.open,{compact:true,disabled:!enabled});
  const ink=():Stroke=>pen?.border??{style:'single',size:.5,color:'auto'};
  const lines=(id:Preset)=>table?wordTableBorderCommands(table,cells,id,ink()):[];
  function apply(id:Preset){
    const commands=lines(id);
    if(pen&&commands.length){pen.preset=id;dispatch(commands)}
  }
  const edges=tools.action(['边框','Borders'],'square',()=>apply(pen?.preset??'bottom'),{compact,disabled:!enabled});
  const options:HTMLButtonElement=tools.menu(['边框选项','Border options'],'square',enabled?[
    ...presets.map(([id,title])=>({label:tools.label(title),disabled:id.startsWith('inside')&&!lines(id).length,
      separated:id==='none'||id==='insideHorizontal',run:()=>apply(id)})),
    {label:tools.label(['边框和底纹…','Borders and shading…']),separated:true,run:()=>openWordCellBorders(tools,target,options)},
  ]:[],true,compact?'position':'element');
  const style=compact?'word-mini-pair':undefined;
  return {bucket:wordSplitButton(bucket,fillOptions,style),edges:wordSplitButton(edges,options,style),ink,enabled};
}

export function wordTableStylePaint(tools:WordTools,target:WordSelection,word:Fields,pen?:WordTablePen) {
  const {bucket,edges,ink,enabled}=wordTablePaintButtons(tools,target,word,pen);
  function update(values:Partial<Stroke>){
    if(!pen)return;
    pen.border={...ink(),...values};refresh();
  }
  const stroke=tools.action(['框线线型','Border style'],'chevron-down',anchor=>{
    tools.app.popups.menu(anchor,strokes.map(([style,title])=>({label:tools.label(title),checked:ink().style===style,
      sample:()=>sample({...ink(),style}),run:()=>update({style})})));
    const popup=anchor.ownerDocument.querySelector<HTMLElement>('.menu[role="menu"]:has([data-word-pen-sample])');
    if(popup)popup.style.blockSize='min(270px,70vh)';
  },{disabled:!enabled});
  const width=tools.action(['框线宽度','Border width'],'chevron-down',anchor=>{
    tools.app.popups.menu(anchor,widths.map(size=>({label:tools.label([size+' 磅',size+' pt']),checked:ink().size===size,
      sample:()=>sample({...ink(),style:'single',size}),run:()=>update({size})})));
  },{disabled:!enabled});
  const color=tools.action(['框线颜色','Border pen color'],'paint-bucket',anchor=>{
    wordColorPalette(tools,word,ink().color,choice=>update({color:stringValue(choice.color)||'auto'}),undefined,undefined,'edge').open(anchor);
  },{disabled:!enabled,compact:true});
  color.classList.add('office-color');
  for(const node of [width,stroke])node.setAttribute('aria-haspopup','menu');
  color.setAttribute('aria-haspopup','dialog');
  function refresh(){
    const value=ink();
    width.dataset.wordPenWidth=String(value.size);
    width.textContent=tools.label([value.size+' 磅 ⌄',value.size+' pt ⌄']);
    width.style.minWidth='76px';
    stroke.dataset.wordPenStyle=value.style;
    stroke.replaceChildren(sample(value),'⌄');
    color.dataset.wordPenColor=value.color;
    color.style.setProperty('--office-swatch',solidColor(value.color)||'#000000');
  }
  refresh();
  return tools.group(['表格绘制','Table pen'],tools.rows([bucket],[edges]),
    tools.rows([stroke],[width,color]));
}
