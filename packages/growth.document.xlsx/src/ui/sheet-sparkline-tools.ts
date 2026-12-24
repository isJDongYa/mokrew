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
import type { SingleEdit, SourceCommand, SheetTools, SheetSelection } from './sheet-workbench.js';
import {sheetAddress,sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import { element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import type {RangePicker} from './sheet-page-setup.js';
import {gridPickButton} from './sheet-tool-controls.js';
import {paintWorksheetSparkline} from './sheet-sparkline.js';

const pointCaptions=[
  ['high',['高点','High point']],['negative',['负点','Negative points']],['last',['尾点','Last point']],
  ['low',['低点','Low point']],['first',['首点','First point']],['markers',['标记','Markers']],
] as const;
const palette=['376092','C45220','707070','DC9100','1486BB','548235','7030A0','C00000','000000'];
const cell=(row:number,column:number)=>sheetColumn(column)+row;
const absolute=(ref:string)=>ref.replace(/^([A-Z]+)(\d+)$/u,'$$$1$$$2');
const styleKeys=['type','lineWeight','colors','markers','high','low','negative','first','last','displayXAxis','displayHidden',
  'rightToLeft','minAxisType','maxAxisType','manualMin','manualMax','dateAxis','dateAxisFormula','displayEmptyCellsAs'];

// Group edits must round-trip unselected members, original color encodings,
// and reference metadata. The calculated samples in the view are not inputs.
function setGroup(sheetId:string,group:Fields,members:Fields[],changes:Fields={},create=false):SourceCommand<'sheet.setSparklineGroup'> {
  const options=Object.fromEntries(styleKeys.filter(key=>group[key]!==undefined).map(key=>[key,group[key]]));
  return {kind:'sheet.setSparklineGroup',sheetId,...(!create?{groupId:stringValue(group.id)}:{}),...options,...changes,
      sparklines:members.map(({targetCell,dataFormula,referenceState})=>{
      if(typeof targetCell!=='string')throw new TypeError('Invalid sparkline cell');
      const state=object(referenceState);
      return {targetCell,...optionalField('dataFormula',typeof dataFormula==='string'||dataFormula===null?dataFormula:undefined),
        ...(referenceState&&typeof referenceState==='object'?{referenceState:{
          ...optionalField('edited',typeof state.edited==='boolean'?state.edited:undefined),
          ...optionalField('split',typeof state.split==='boolean'?state.split:undefined),
          ...optionalField('adjusted',typeof state.adjusted==='boolean'?state.adjusted:undefined),
          ...optionalField('adjust',typeof state.adjust==='boolean'?state.adjust:undefined),
        }}:{})};
    })};
}

export function sparklineTab(tools:SheetTools,sheet:Fields,selection:SheetSelection,types:readonly (readonly ['line'|'column'|'stacked', OfficeOption[1]])[],locked:boolean,pick:RangePicker){
  const all=records(sheet.sparklines);
  const current=all.find(item=>item.targetCell===selection.cell);
  if(!current)return;
  const t=(cn:string,en:string)=>tools.label([cn,en]);
  const group=object(current.group),id=selection.sheet;
  const members=all.filter(item=>object(item.group).id===group.id);
  const bounds=(selection.ranges??[selection.range]).map(sheetRange);
  const selected=all.filter(item=>{
    const spot=sheetAddress(stringValue(item.targetCell));
    return spot&&bounds.some(b=>b&&spot.row>=b.start.row&&spot.row<=b.end.row&&spot.column>=b.start.column&&spot.column<=b.end.column);
  });
  const groups=new Set(selected.map(item=>object(item.group).id));
  const multi=groups.size>1;
  const apply=(commands:SingleEdit[])=>tools.app.act(()=>tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands}));
  const update=(change:Fields)=>apply([setGroup(id,group,members,change)]);
  const remove=(groupId:unknown):SourceCommand<'sheet.deleteSparklineGroup'>=>({kind:'sheet.deleteSparklineGroup',sheetId:id,groupId:stringValue(groupId)});
  const subtract=(join:boolean)=>{
    const edits:SingleEdit[]=[];
    for(const key of groups){
      if(join&&key===group.id)continue;
      const others=all.filter(item=>object(item.group).id===key&&!selected.includes(item));
      edits.push(others.length?setGroup(id,object(itemAt(others, 0).group),others):remove(key));
    }
    if(join)edits.push(setGroup(id,group,[...members,...selected.filter(item=>!members.includes(item))]));
    apply(edits);
  };
  const split=()=>{
    const edits:SingleEdit[]=[];
    for(const key of groups){
      const lines=all.filter(item=>object(item.group).id===key);
      if(lines.length<2)continue;
      const other=lines.filter(item=>!selected.includes(item));
      const separated=lines.filter(item=>selected.includes(item));
      if(!other.length && separated.length)other.push(...separated.splice(0,1));
      const original=object(itemAt(lines, 0).group);
      edits.push(setGroup(id,original,other),...separated.map(line=>setGroup(id,original,[line],{},true)));
    }
    if(edits.length)apply(edits);
  };
  const menu=(label:Caption,icon:string,items:MenuAction[],compact=false)=>{
    const control=tools.menu(label,icon,items,compact,'position');
    control.disabled=locked;return control;
  };
  const noOp=()=>{};
  const toggle=(name:Caption,key:string):MenuAction=>({label:tools.label(name),checked:!!group[key],toggle:true,run:()=>update({[key]:!group[key]})});
  const location=(line:Fields)=>absolute(stringValue(line.targetCell));
  const source=(line:Fields)=>{
    const range=stringValue(line.dataFormula);
    return sheetRange(range)?.sheet===sheet.name?range.slice(range.lastIndexOf('!')+1):range;
  };
  const transpose=()=>{
    if(members.length<2)return;
    const ranges=members.map(line=>sheetRange(stringValue(line.dataFormula)));
    const first=ranges[0];if(!first)return;
    const prefix=stringValue(itemAt(members, 0).dataFormula);
    const rows=first.start.row===first.end.row;
    const vary=rows?'row':'column',fixed=rows?'column':'row';
    if(first.end[fixed]-first.start[fixed]+1!==members.length||!ranges.every((range,index)=>
      range&&range.sheet===first.sheet&&range.start[vary]===first.start[vary]+index&&range.start[vary]===range.end[vary]&&
      range.start[fixed]===first.start[fixed]&&range.end[fixed]===first.end[fixed]))return;
    const output=members.map((item,i)=>{
      const point=(k:number)=>rows?cell(first.start.row+k,first.start.column+i):cell(first.start.row+i,first.start.column+k);
      return {...item,dataFormula:prefix.slice(0,prefix.lastIndexOf('!')+1)+point(0)+':'+point(members.length-1)};
    });
    return setGroup(id,group,output);
  };
  const swap=transpose();
  const pickInput=(label:string)=>(control:HTMLInputElement)=>{
    const wrap=element('div','sheet-sparkline-source');
    control.placeholder=label;
    const action=gridPickButton(tools.app,wrap,control,pick);
    action.setAttribute('aria-label',t('选择','Select ')+label);
    wrap.append(control,action);
    return wrap;
  };
  const edit=(whole:boolean)=>{
    const lines=whole?members:[current];
    const data=lines.map(source).join(';');
    const targets=lines.map(location).join(';');
    tools.app.form(dataMenu.getBoundingClientRect(),[
      {id:'data',label:t('数据区域','Data range'),value:data,decorateInput:pickInput(t('数据区域','Data range'))},
      ...(whole?[{id:'targets',label:t('位置区域','Location range'),value:targets,decorateInput:pickInput(t('位置区域','Location range'))}]:[]),
    ],values=>{
      const parse=(value:string,dest:boolean)=>{
        const parts=value.trim().replace(/^=/u,'').split(/[;；]/u).map(part=>part.trim());
        if(parts.length===1){
          const area=sheetRange(itemAt(parts, 0));
          if(area){
            const {start,end}=area;
            const height=end.row-start.row+1,width=end.column-start.column+1;
            if(dest&&area.sheet&&area.sheet!==sheet.name)throw new Error(t('位置必须在当前工作表内','Choose a location on this worksheet'));
            if(dest&&height*width===lines.length)return lines.map((_,i)=>cell(start.row+Math.floor(i/width),start.column+i%width));
            if(!dest&&lines.length>1){
              const prefix=itemAt(parts, 0).slice(0,itemAt(parts, 0).lastIndexOf('!')+1);
              if(height===lines.length)return lines.map((_,i)=>prefix+cell(start.row+i,start.column)+':'+cell(start.row+i,end.column));
              if(width===lines.length)return lines.map((_,i)=>prefix+cell(start.row,start.column+i)+':'+cell(end.row,start.column+i));
            }
          }
        }
        if(parts.length!==lines.length||parts.some(v=>!v||dest&&!sheetAddress(v)))
          throw new Error(t('请为每个迷你图指定一条数据和一个位置，可用分号分隔','Provide one data range and location per sparkline, separated by semicolons'));
        return parts.map(part=>dest?part.replaceAll('$','').toUpperCase():part);
      };
      const formulas=parse(values.data??'',false);
      const destinations=whole?parse(values.targets??'',true):[current.targetCell];
      const result=members.map(line=>{
        const i=lines.indexOf(line);if(i<0)return line;
        const dataFormula=formulas[i]===source(line)?line.dataFormula:formulas[i];
        return {...line,dataFormula,targetCell:destinations[i]};
      });
      return tools.dispatch(setGroup(id,group,result));
    });
  };
  const dataMenu=menu(['编辑数据','Edit data'],'pencil',[
    {label:t('编辑组位置和数据','Edit group location and data'),run:()=>edit(true)},
    {label:t('编辑单个迷你图的数据','Edit a single sparkline'),run:()=>edit(false)},
    {label:t('隐藏和空单元格','Hidden and empty cells'),run:()=>tools.app.form(dataMenu.getBoundingClientRect(),[
      {id:'mode',label:t('空单元格显示为','Show empty cells as'),value:stringValue(group.displayEmptyCellsAs),options:[
        {value:'gap',label:t('空距','Gaps')},{value:'zero',label:t('零','Zero')},{value:'span',label:t('用直线连接数据点','Connect points with a line')},
      ]},
      {id:'hidden',label:t('隐藏行列中的数据','Data in hidden rows and columns'),value:group.displayHidden?'show':'hide',
        options:[{value:'hide',label:t('忽略','Ignore')},{value:'show',label:t('显示','Show')}]},
    ],values=>tools.dispatch(setGroup(id,group,members,{displayEmptyCellsAs:values.mode,displayHidden:values.hidden==='show'})))},
    tools.item(['切换行列','Switch row/column'],swap),
  ]);
  const axisBounds=(min:boolean):MenuAction[]=>{
    const key=min?'minAxisType':'maxAxisType',value=min?'manualMin':'manualMax';
    const name=min?t('最小值','Minimum'):t('最大值','Maximum');
    const set=(mode:string,manual?:number)=>({[key]:mode,[value]:manual});
    return [
      {label:name+t(' · 每个迷你图自动',' · automatic for each'),separated:true,checked:group[key]==='individual',run:()=>update(set('individual'))},
      {label:name+t(' · 所有迷你图统一',' · same for all'),checked:group[key]==='group',run:()=>update(set('group'))},
      {label:name+t(' · 自定义',' · custom'),checked:group[key]==='custom',run:()=>{
        const initial=stringValue(group[value]??(min?current.groupMinimum:current.groupMaximum));
        tools.app.form(axis.getBoundingClientRect(),[{id:'bound',type:'number',step:'any',label:name,value:initial}],({bound})=>{
          if(!bound?.trim()||!Number.isFinite(Number(bound)))throw new TypeError(t('请输入有效数值','Enter a valid number'));
          return tools.dispatch(setGroup(id,group,members,set('custom',Number(bound))));
        });
      }},
    ];
  };
  const axis=menu(['坐标轴','Axis'],'chart-no-axes-combined',[
    {label:t('常规坐标轴类型','General axis'),checked:!group.dateAxis,run:()=>update({dateAxis:false,dateAxisFormula:undefined})},
    {label:t('日期坐标轴类型','Date axis'),checked:!!group.dateAxis,run:()=>{
      tools.app.form(axis.getBoundingClientRect(),[{id:'date',label:t('日期区域','Date range'),value:stringValue(group.dateAxisFormula)}],({date})=>{
        if(!date?.trim())throw new Error(t('请选择日期区域','Choose a date range'));
        return tools.dispatch(setGroup(id,group,members,{dateAxis:true,dateAxisFormula:date.trim().replace(/^=/u,'')}));
      });
    }},
    toggle(['显示坐标轴','Show axis'],'displayXAxis'),toggle(['从右到左绘制','Plot right to left'],'rightToLeft'),
    ...axisBounds(true),...axisBounds(false),
  ]);
  const setColor=(role:string,hex:string)=>update({colors:{...object(group.colors),[role]:{rgb:'FF'+hex}}});
  const picker=(role:string):MenuAction[]=>palette.map(hex=>({label:'#'+hex,swatch:'#'+hex,run:()=>setColor(role,hex),
    checked:stringValue(object(object(group.colors)[role]).rgb)==='FF'+hex}));
  const series=menu(['迷你图颜色','Sparkline color'],'palette',[
    ...picker('series'),
    {label:t('粗细','Weight'),separated:true,children:[.25,.5,.75,1,1.5,2.25,3,4.5,6].map(n=>({
      label:n+t(' 磅',' pt'),checked:group.lineWeight===n,run:()=>update({lineWeight:n}),
    })),run:noOp},
  ]);
  const marks=menu(['标记颜色','Marker color'],'paint-bucket',pointCaptions.map(([key,caption])=>({
    label:tools.label(caption),children:picker(key),run:noOp,
  })));
  const gallery=element('div','sheet-sparkline-gallery');
  for(const [index,hex] of palette.slice(0,6).entries()){
    const title:Caption=['迷你图样式 '+(index+1),'Sparkline style '+(index+1)];
    const style=Object.fromEntries(['series','negative','axis','markers','first','last','high','low'].map(k=>
      [k,{rgb:'FF'+(k==='negative'?'C00000':k==='axis'?'707070':hex)}]));
    const control=tools.command(title,'chart-line',locked?undefined:setGroup(id,group,members,{colors:style}),
      {pressed:stringValue(object(object(group.colors).series).rgb)==='FF'+hex});
    const sample=paintWorksheetSparkline({values:[2,0,5,1,4,-2,3],group:{type:group.type,colors:style}},52,32);
    if(sample)control.replaceChildren(sample);
    gallery.append(control);
  }
  const markButtons=pointCaptions.map(([key,caption])=>tools.action(caption,group[key]?'square-check':'square',()=>update({[key]:!group[key]}),
    {pressed:!!group[key],disabled:locked||key==='markers'&&group.type!=='line'}));
  const clear=menu(['清除','Clear'],'eraser',[
    {label:t('清除所选迷你图','Clear selected sparklines'),run:()=>subtract(false)},
    {label:t('清除所选迷你图组','Clear selected sparkline groups'),run:()=>apply([...groups].map(remove))},
  ]);
  return {...tools.tab('sparkline',['迷你图工具','Sparkline tools'],
    tools.group(['数据','Data'],dataMenu),
    tools.group(['类型','Type'],...types.map(([type,caption])=>tools.command(caption,
      type==='line'?'chart-line':type==='column'?'chart-column':'chart-no-axes-column',locked?undefined:{
        kind:'sheet.setSparklineType',sheetId:id,groupId:stringValue(group.id),type,
      },{pressed:group.type===type}))),
    tools.group(['显示','Show'],tools.rows(markButtons.slice(0,3),markButtons.slice(3))),
    tools.group(['样式','Style'],gallery,tools.rows([series],[marks])),
    tools.group(['组合','Group'],axis,tools.rows([
      tools.action(['组合','Group'],'group',()=>subtract(true),{disabled:locked||!multi})],[
      tools.action(['取消组合','Ungroup'],'ungroup',split,{disabled:locked||!all.some(v=>groups.has(object(v.group).id)&&
        !selected.includes(v))&&selected.length<=groups.size})]),clear)),contextual:true};
}
