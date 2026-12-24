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
import { readWordPreference, wordValues } from './word-values.js';
import { svgNamespace } from '@mokrew/docx-shared/static-svg';
import { button, element } from '@mokrew/workbench/ui/elements';
import { galleryTabs, insertGallery } from './word-insert-gallery.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Graphic=[name:string,label:Caption,path:string,angle?:number];
type Category=[Caption,Graphic[]];
const bearings:Caption[]=[
  ['向右','Right'],['右下','Down right'],['向下','Down'],['左下','Down left'],
  ['向左','Left'],['左上','Up left'],['向上','Up'],['右上','Up right'],
];
const arrows:Graphic[]=[
  ['line',['箭头','arrow'],'M3 12h18m-6-6 6 6-6 6'],
  ['chevron',['折角','chevron'],'M9 5l7 7-7 7'],
  ['double',['双折角','double chevron'],'M5 6l6 6-6 6m8-12 6 6-6 6'],
  ['wide',['宽箭头','block arrow'],'M3 9h9V4l9 8-9 8v-5H3Z'],
  ['ring',['圆框箭头','circled arrow'],'M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0M7 12h10m-4-4 4 4-4 4'],
  ['arrive',['到达','arrival'],'M3 12h13m-5-5 5 5-5 5M20 5v14'],
];
const letters=[
  'M5 20 12 4l7 16M8 14h8','M6 20V4h7a4 4 0 0 1 0 8H6h8a4 4 0 0 1 0 8Z',
  'M18 6a8 8 0 1 0 0 12','M6 4h5a8 8 0 0 1 0 16H6Z','M18 4H6v16h12M6 12h9',
  'M18 4H6v16M6 12h9','M18 6a8 8 0 1 0 1 11v-5h-6','M6 4v16M18 4v16M6 12h12',
  'M8 4h8M12 4v16M8 20h8','M8 4h10m-3 0v11a5 5 0 0 1-10 0','M6 4v16M18 4 6 14m5-4 7 10',
  'M6 4v16h12','M4 20V4l8 11 8-11v16','M6 20V4l12 16V4','M19 12a7 8 0 1 1-14 0 7 8 0 1 1 14 0',
  'M6 20V4h8a4.5 4.5 0 0 1 0 9H6','M19 12a7 8 0 1 1-14 0 7 8 0 1 1 14 0M13 15l6 6',
  'M6 20V4h8a4.5 4.5 0 0 1 0 9H6m6 0 6 7','M18 6C14 2 6 4 6 8s12 4 12 8-8 6-12 2',
  'M5 4h14m-7 0v16','M6 4v10a6 6 0 0 0 12 0V4','M5 4l7 16 7-16','M3 4l4 16 5-12 5 12 4-16',
  'M6 4l12 16M6 20 18 4','M5 4l7 9 7-9m-7 9v7','M5 4h14L5 20h14',
];
const categories:Category[]=[
  [['箭头方向','Arrows'],arrows.flatMap(([key,label,path])=>bearings.map(([cn,en],i):Graphic=>
    [key+'-'+i,[cn+label[0],en+' '+label[1]],path,i*45]))],
  [['字母','Letters'],letters.map((path,i):Graphic=>{
    const letter=String.fromCharCode(65+i);
    return ['letter-'+letter,['字母 '+letter,'Letter '+letter],path];
  })],
  [['公式符号','Math symbols'],[
    ['plus',['加号','Plus'],'M4 12h16M12 4v16'],['minus',['减号','Minus'],'M4 12h16'],
    ['times',['乘号','Multiply'],'M5 5l14 14M5 19 19 5'],['divide',['除号','Divide'],'M4 12h16M12 6v.5m0 11v.5'],
    ['equal',['等号','Equal'],'M4 9h16M4 15h16'],['not-equal',['不等号','Not equal'],'M4 9h16M4 15h16M16 4 8 20'],
    ['plus-minus',['正负号','Plus or minus'],'M5 10h14M12 3v14M5 21h14'],
    ['root',['根号','Square root'],'M3 12h3l3 7 5-14h7'],['sum',['求和','Sum'],'M19 7V4H5l8 8-8 8h14v-3'],
    ['greater',['大于号','Greater than'],'M6 5l12 7-12 7'],['less',['小于号','Less than'],'M18 5 6 12l12 7'],
    ['pi',['圆周率','Pi'],'M3 8q1-3 4-3h14M9 5l-2 15M16 5v12q0 4 4 2'],
  ]],
  [['基础形状','Shapes'],[
    ['square',['方形','Square'],'M4 4h16v16H4Z'],['circle',['圆形','Circle'],'M21 12a9 9 0 1 0-18 0 9 9 0 1 0 18 0'],
    ['triangle',['三角形','Triangle'],'M12 3 22 20H2Z'],['diamond',['菱形','Diamond'],'M12 2 22 12 12 22 2 12Z'],
    ['pentagon',['五边形','Pentagon'],'M12 2 22 10l-4 11H6L2 10Z'],['hexagon',['六边形','Hexagon'],'M7 3h10l5 9-5 9H7l-5-9Z'],
    ['star',['五角星','Star'],'M12 2l3 7h7l-6 5 2 7-6-4-6 4 2-7-6-5h7Z'],
    ['heart',['心形','Heart'],'M12 21C10 19 2 13 2 8Q3 0 12 7Q21 0 22 8C22 13 14 19 12 21Z'],
  ]],
  [['动植物','Nature'],[
    ['leaf',['叶片','Leaf'],'M5 18Q0 7 21 3q-1 20-16 15ZM3 21 16 8M9 15v-4'],
    ['sprout',['幼苗','Sprout'],'M12 21v-8Q12 4 3 5q0 9 9 8M12 16Q12 7 21 8q0 8-9 8M6 21h12'],
    ['tree',['树木','Tree'],'M12 2 5 11h3l-5 7h18l-5-7h3ZM12 18v4'],
    ['fish',['游鱼','Fish'],'M6 12q8-12 16 0-8 12-16 0L2 7v10ZM16 11v.25'],
    ['cat',['小猫','Cat'],'M4 10 3 3l6 4q3-1 6 0l6-4-1 7q3 10-8 10T4 10ZM8 12v.5m8-.5v.5M11 15h2l-1 1Z'],
    ['bird',['飞鸟','Bird'],'M2 7q7-1 10 6 3-7 10-6M12 13l-2 3m2-3 2 3'],
  ]],
];

function vector([,,path,angle]:Graphic) {
  const svg=document.createElementNS(svgNamespace,'svg');
  svg.setAttribute('xmlns',svgNamespace);
  svg.setAttribute('width','24');svg.setAttribute('height','24');svg.setAttribute('viewBox','0 0 24 24');
  const stroke=document.createElementNS(svgNamespace,'path');
  stroke.setAttribute('d',path);
  stroke.setAttribute('fill','none');stroke.setAttribute('stroke','#206680');
  stroke.setAttribute('stroke-width','1.8');stroke.setAttribute('stroke-linecap','round');stroke.setAttribute('stroke-linejoin','round');
  if(angle)stroke.setAttribute('transform','rotate('+angle+' 12 12)');
  svg.append(stroke);
  return svg;
}

export function wordIconGallery(tools:OfficeTools,anchor:HTMLElement,quick:Category[],
    insert:(name:string,label:string,svg:string)=>Promise<void>,fromFile:()=>void){
  const gallery=insertGallery(tools,anchor,'icons',['本机图库','Local icons'],['搜索图标','Search icons']);
  const {panel,header,search,grid,footer}=gallery;
  const storage='mokrew.docx.icon.favorites.v1';
  const all=[...categories,...quick].flatMap(([,items])=>items);
  let saved:unknown;
  try {saved=readWordPreference(storage)} catch { /* Ignore invalid local settings. */ }
  const favorites=new Set(all.map(([name])=>name).filter(name=>wordValues(saved).includes(name)));
  let category=0,onlyFavorites=false;
  const favorite=button(tools.label(['我的收藏','Favorites']),()=>{
    onlyFavorites=!onlyFavorites;
    favorite.setAttribute('aria-pressed',String(onlyFavorites));
    search.value='';
    render();
  },'star','word-icon-favorites');
  favorite.append(element('span','',tools.label(['收藏','Favorites'])));
  favorite.setAttribute('aria-pressed','false');
  header.append(favorite);
  const tabs=galleryTabs(tools.label(['图标分类','Icon categories']),categories.map(([name])=>tools.label(name)),i=>{
    category=i;onlyFavorites=false;
    favorite.setAttribute('aria-pressed','false');
    search.value='';render();
  });
  panel.insertBefore(tabs.row,grid);
  const active=element('span','word-icon-name');
  const file=button(tools.label(['从 SVG 文件插入','Insert from SVG file']),()=>{tools.app.popups.close();fromFile()});
  file.setAttribute('role','menuitem');
  footer.append(active,file);
  function iconCell(tile:HTMLButtonElement,item:Graphic){
    const cell=element('div','word-icon-cell');
    const key=item[0];
    const toggle=button('',()=>{
      if(favorites.has(key))favorites.delete(key);else favorites.add(key);
      try {localStorage.setItem(storage,JSON.stringify([...favorites]))} catch { /* Keep this gallery usable. */ }
      if(onlyFavorites){render();favorite.focus()}
      else update();
    },'star','word-icon-save');
    const update=()=>{
      const selected=favorites.has(key);
      const label=tools.label(selected?['取消收藏','Remove favorite']:['添加收藏','Add favorite'])+' · '+tools.label(item[1]);
      toggle.setAttribute('aria-label',label);
      toggle.dataset.hint=label;
      toggle.setAttribute('aria-pressed',String(selected));
    };
    update();
    cell.append(tile,toggle);
    return cell;
  }
  const choice=(item:Graphic,shortcut=false)=>{
    const [key,name]=item,label=tools.label(name),graphic=vector(item);
    const choose=button(label,()=>{
      tools.app.popups.close();
      tools.app.act(()=>insert(key+'.svg',label,btoa(graphic.outerHTML)));
    });
    choose.dataset.iconName=key;
    choose.dataset.hint=label;
    if(shortcut){
      const image=element('img');
      image.alt='';image.src='data:image/svg+xml;base64,'+btoa(graphic.outerHTML);
      choose.replaceChildren(image);choose.setAttribute('role','menuitem');
    }else choose.replaceChildren(graphic);
    return choose;
  };
  const shortcuts=element('div','word-icon-quick');
  for(const [label,icons] of quick){
    const group=element('div');
    const title=button(tools.label(label),()=>{});
    title.disabled=true;title.setAttribute('role','menuitem');
    group.append(title,...icons.map(item=>choice(item,true)));
    shortcuts.append(group);
  }
  panel.insertBefore(shortcuts,footer);
  function render(){
    const query=search.value.trim().toLowerCase();
    const list=onlyFavorites?all.filter(([name])=>favorites.has(name)):query?all:itemAt(categories, category)[1];
    const items=list.filter(([key,caption])=>[key,...caption].some(value=>value.toLowerCase().includes(query)));
    shortcuts.hidden=onlyFavorites||!!query;
    tabs.mark(onlyFavorites||query?-1:category);
    itemAt(tabs.row.querySelectorAll('button'), category).tabIndex=0;
    active.textContent='';
    gallery.show(items.map(item=>choice(item)),onlyFavorites&&!query?['暂无收藏','No favorites yet']:
      ['未找到匹配的图标','No matching icons'],i=>{active.textContent=tools.label(itemAt(items, i)[1])},(tile,i)=>iconCell(tile,itemAt(items, i)));
  }
  search.addEventListener('input',render);
  render();gallery.open();
}
