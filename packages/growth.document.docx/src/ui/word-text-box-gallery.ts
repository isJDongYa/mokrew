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
import { itemAt } from '@mokrew/contracts/field-values';
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { svg } from '@mokrew/document/ui/office-svg';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { galleryTabs, insertGallery } from './word-insert-gallery.js';

type Geometry='rect'|'roundRect'|'ellipse'|'wedgeRoundRectCallout'|'hexagon'|'snip2DiagRect';
type Design={key:string; label:Caption; geometry:Geometry; group:number; use:number; width:number; height:number};
const designs:Design[]=[
  {key:'wire',label:['线框','outline'],geometry:'rect',group:1,use:1,width:216,height:82},
  {key:'rect',label:['矩形','rectangle'],geometry:'rect',group:2,use:2,width:204,height:96},
  {key:'round',label:['圆角框','rounded box'],geometry:'roundRect',group:2,use:0,width:186,height:90},
  {key:'bubble',label:['气泡','speech bubble'],geometry:'wedgeRoundRectCallout',group:3,use:1,width:160,height:96},
  {key:'hex',label:['六边形','hexagon'],geometry:'hexagon',group:4,use:3,width:153,height:92},
  {key:'snip',label:['切角框','snipped box'],geometry:'snip2DiagRect',group:4,use:2,width:195,height:91},
  {key:'circle',label:['圆形','circle'],geometry:'ellipse',group:5,use:3,width:112,height:112},
];
const colors:[name:Caption,fill:string,border:string][]=[
  [['湖蓝','Lake blue'],'#E7F4F8','#206680'],[['青竹','Bamboo'],'#E0F5EA','#236E53'],
  [['天蓝','Sky blue'],'#EBF2FF','#3665AA'],[['浅紫','Lilac'],'#F3ECFC','#774D9D'],
  [['橙黄','Amber'],'#FFF3DC','#A66118'],[['浅桃','Peach'],'#FDECE8','#A54B38'],
  [['玫红','Rose'],'#FFEFF5','#A3446C'],[['麦黄','Wheat'],'#FFF7D5','#8E6A20'],
  [['墨灰','Graphite'],'#F1F3F5','#454D54'],[['松绿','Pine'],'#E2F1F0','#255B58'],
  [['靛蓝','Indigo'],'#EAEFFA','#34426F'],[['砂岩','Sandstone'],'#F7F1E9','#73604F'],
];
const groups:[Caption,Caption[]][]=[
  [['形状','Shape'],[['精选','Featured'],['线框','Outlines'],['矩形','Rectangles'],['气泡','Bubbles'],['异形','Other shapes'],['圆形','Circles']]],
  [['风格','Style'],[['清新','Fresh'],['暖色','Warm'],['沉静','Muted']]],
  [['用途','Purpose'],[['提示','Tips'],['引语','Quotes'],['摘要','Summary'],['标记','Labels']]],
  [['行业','Industry'],[['教育','Education'],['医疗','Healthcare'],['工程','Engineering'],['商务','Business']]],
];
const directions:Caption[]=[['横向','Horizontal'],['竖向','Vertical']];
const catalog=colors.flatMap(([color,fill,border],index)=>designs.map(design=>({
  ...design,color,index,fill:design.key==='wire'?'#FFFFFF':fill,border,
})));
type Preset=typeof catalog[number];
const featured=[0,9,17,25,33,41,43,49,58,66,74,82,5,13,21].map(index=>itemAt(catalog, index));

function filter(tab:number,group:number) {
  if(tab===0)return group===0?featured:catalog.filter(item=>item.group===group);
  if(tab===1)return catalog.filter(item=>Math.floor(item.index/4)===group && item.key!=='wire');
  if(tab===2)return catalog.filter(item=>item.use===group);
  const schemes=itemAt([[2,4,3],[1,0,9],[8,10,0],[11,7,10]], group);
  return schemes.flatMap(index=>catalog.filter(item=>item.index===index && item.key!=='wire'));
}

// The preview, writing direction and editable body come from one preset.
// Use the native text rectangle to keep the inset area inside angled edges.
function designTile(tools:OfficeTools,preset:Preset,vertical:boolean,afterParagraphId:string){
  const {geometry,key,label,color,index,fill,border}=preset;
  const width=vertical?preset.height:preset.width,height=vertical?preset.width:preset.height;
  const result=resolveDrawingShapeGeometry({kind:'preset',preset:geometry,adjustments:[]},width,height);
  if(!('paths' in result) || !result.paths.length)throw new Error('Unknown text box preset '+geometry);
  const limits=result.textBounds;
  const insets={
    left:Math.max(12,Math.ceil(limits?.left??0)),right:Math.max(12,Math.ceil(width-(limits?.right??width))),
    top:Math.max(9,Math.ceil(limits?.top??0)),bottom:Math.max(9,Math.ceil(height-(limits?.bottom??height))),
  };
  const name=tools.label([color[0]+label[0],color[1]+' '+label[1]]);
  const text=tools.label(['输入文字','Your text']);
  const tile=button(name,()=>{
    tools.app.popups.close();
    tools.app.act(()=>tools.dispatch({kind:'word.insertTextBox',name,text,geometry,fill,border,width,height,insets,
      direction:vertical?'eaVert':'horz',...(afterParagraphId?{afterParagraphId}:{})}));
  });
  tile.dataset.boxPreset=key+'-'+index;
  tile.dataset.geometry=geometry;
  tile.dataset.hint=name;
  const extent=height*(geometry==='wedgeRoundRectCallout'?1.125:1);
  const art=svg('svg',{viewBox:[-3,-3,width+6,extent+6].join(' '),'aria-hidden':'true'});
  for(const path of result.paths)art.append(svg('path',{d:path.d,fill:path.fill==='none'?'none':fill,
    stroke:path.stroke?border:'none','stroke-width':2,'stroke-linejoin':'round'}));
  const title=svg('text',{x:width/2,y:height/2,'dominant-baseline':'central','text-anchor':'middle',
    'font-size':Math.min(16,(vertical?height:width)*.65/text.length),'writing-mode':vertical?'vertical-rl':'horizontal-tb',fill:border});
  title.textContent=text;
  art.append(title);tile.replaceChildren(art);
  return tile;
}

function directionFilter(tools:OfficeTools,select:(vertical:boolean)=>void){
  let selected=0;
  const control=button(tools.label(['文本框方向','Text box orientation']),()=>{
    const menu=element('div','menu word-box-directions');
    menu.setAttribute('role','menu');
    if(control.ariaLabel)menu.setAttribute('aria-label',control.ariaLabel);
    const options=directions.map((name,index)=>{
      const option=button(tools.label(name),()=>{
        tools.app.popups.close(true);
        selected=index;update();select(index===1);
      });
      option.setAttribute('role','menuitemradio');
      option.setAttribute('aria-checked',String(index===selected));
      if(index===selected)option.append(icon('check'));
      return option;
    });
    menu.append(...options);
    menu.addEventListener('keydown',event=>{
      if(!['ArrowUp','ArrowDown','Home','End','Tab'].includes(event.key))return;
      event.stopPropagation();event.preventDefault();
      if(event.key==='Tab'){tools.app.popups.close(true);return}
      const end=event.key==='End'||event.key!=='Home'&&document.activeElement===options[0];
      itemAt(options, end?1:0).focus();
    });
    control.setAttribute('aria-expanded','true');
    tools.app.popups.open(control,menu,false,false,'bottom',()=>control.setAttribute('aria-expanded','false'));
    itemAt(options, selected).focus();
  });
  const update=()=>{
    const name=tools.label(itemAt(directions, selected));
    control.replaceChildren(element('span','',name),icon('chevron-down'));
    control.setAttribute('aria-description',name);
  };
  control.setAttribute('aria-haspopup','menu');control.setAttribute('aria-expanded','false');
  update();
  return control;
}

export function wordTextBoxGallery(tools:OfficeTools,anchor:HTMLElement,afterParagraphId:string,place:(vertical?:boolean)=>void) {
  const gallery=insertGallery(tools,anchor,'boxes',['文本框','Text box'],['搜索文本框','Search text boxes']);
  const {panel,header,search,grid,footer}=gallery;
  const commands=element('div','menu word-box-commands');
  commands.setAttribute('role','menu');commands.setAttribute('aria-label',tools.label(['绘制文本框','Draw a text box']));
  const options:Caption[]=[...directions,['多行文字','Multiline text']];
  const actions=options.map((option,index)=>{
    const label=tools.label(option);
    const btn=button(label,()=>{tools.app.popups.close();place(index===1)});
    btn.setAttribute('role','menuitem');
    btn.prepend(icon(itemAt(['align-left','arrow-down','rows-3'], index)));
    return btn;
  });
  commands.append(...actions);
  commands.addEventListener('keydown',event=>{
    if(!['ArrowDown','ArrowUp','ArrowLeft','ArrowRight','Home','End'].includes(event.key))return;
    event.preventDefault();
    const delta=event.key==='ArrowDown'||event.key==='ArrowRight'?1:-1;
    const index=actions.findIndex(action=>action===document.activeElement);
    actions[event.key==='Home'?0:event.key==='End'?2:(index+delta+3)%3]?.focus();
  });
  panel.prepend(commands);
  let tab=0,group=0,vertical=false;
  header.append(directionFilter(tools,direction=>{vertical=direction;render()}));
  const primary=galleryTabs(tools.label(['预设分类','Preset categories']),groups.map(([title])=>tools.label(title)),i=>{
    tab=i;group=0;search.value='';
    secondary.replaceWith(secondary=filters());
    render();
  });
  const filters=()=>{
    const row=galleryTabs(tools.label(itemAt(groups, tab)[0]),itemAt(groups, tab)[1].map(name=>tools.label(name)),index=>{
      group=index;search.value='';render();
    }).row;
    row.classList.add('word-box-filters');return row;
  };
  let secondary=filters();
  header.after(primary.row,secondary);
  footer.hidden=true;
  function render(){
    const query=search.value.trim().toLowerCase();
    const matches=filter(tab,group).filter(item=>[...item.color,...item.label].some(v=>v.toLowerCase().includes(query)));
    grid.dataset.direction=vertical?'eaVert':'horz';
    gallery.show(matches.map(item=>designTile(tools,item,vertical,afterParagraphId)),['未找到匹配的文本框','No matching text boxes']);
  }
  search.addEventListener('input',render);
  render();gallery.open();
}
