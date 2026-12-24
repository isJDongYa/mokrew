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
import type { SlideCommand } from './slide-command.js';
import { isPptxDiagramComposite, pptxDiagramComposite, pptxDiagramComposites,
  type PptxDiagramComposite } from '@mokrew/pptx-shared/pptx-diagram-layouts';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Kind = PptxDiagramComposite | 'process' | 'hierarchy' | 'picture';
type Entry = { kind: Kind; group: Caption; title: Caption; use: Caption; count: number };
const entries: Entry[] = [
  {kind:'list',group:['列表','List'],title:['基本列表','Basic list'],count:2,
    use:['并列展示同等重要的内容，例如材料清单。','Present items of equal importance, such as a list of materials.']},
  {kind:'process',group:['流程','Process'],title:['水平流程','Horizontal process'],count:3,
    use:['沿箭头说明依次进行的步骤。','Show successive steps along the arrow.']},
  {kind:'cycle',group:['循环','Cycle'],title:['基本循环','Basic cycle'],count:4,
    use:['围绕闭合路径说明重复发生的阶段。','Show recurring stages around a loop.']},
  {kind:'hierarchy',group:['层次结构','Hierarchy'],title:['组织结构图','Organization chart'],count:3,
    use:['第一个节点为上级，其余节点为直属下级。','Place the first node above its direct reports.']},
  {kind:'relationship',group:['关系','Relationship'],title:['双向关系','Mutual relationship'],count:2,
    use:['用双向箭头展示两者如何相互作用。','Connect two interacting items with a two-way arrow.']},
  {kind:'matrix',group:['矩阵','Matrix'],title:['基本矩阵','Basic matrix'],count:4,
    use:['按行列比较四项内容。','Compare four items by row and column.']},
  {kind:'pyramid',group:['棱锥图','Pyramid'],title:['分层棱锥图','Stepped pyramid'],count:3,
    use:['从上到下依次说明各个层级。','Describe successive levels from top to bottom.']},
  {kind:'picture',group:['图片','Picture'],title:['图片说明列表','Captioned pictures'],count:2,
    use:['将选中图片和它们的说明转换为图示。','Convert selected pictures and their captions into a diagram.']},
];

function preview(kind:Kind, labels:string[], accent:string) {
  const count=labels.length;
  const group=document.createElementNS('http://www.w3.org/2000/svg','svg');
  group.setAttribute('viewBox','-4 -3 308 156');
  group.setAttribute('aria-hidden','true');
  const draw=(tag:string,attrs:Record<string,string|number>)=>{
    const node=document.createElementNS('http://www.w3.org/2000/svg',tag);
    for(const [name,val] of Object.entries(attrs)) node.setAttribute(name,String(val));
    group.append(node);
    return node;
  };
  const card=(index:number,x:number,y:number,w:number,h:number,preset='roundRect')=>{
    if(preset==='ellipse') draw('ellipse',{cx:x,cy:y,rx:w/2,ry:h/2,fill:accent});
    else if(preset==='trapezoid') draw('path',{d:'M'+(x-w/2)+' '+(y+h/2)+'l'+(h/4)+' '+(-h)+'h'+(w-h/2)+'l'+(h/4)+' '+h+'z',fill:accent});
    else draw('rect',{x:x-w/2,y:y-h/2,width:w,height:h,fill:accent,rx:preset==='rect'?0:5});
    const text=Array.from(labels[index] || ''),size=Math.min(14,h*.68),max=Math.max(2,Math.floor(w*.87/size));
    const node=draw('text',{x,y,'dominant-baseline':'central','text-anchor':'middle','font-size':size,fill:'#ffffff'});
    node.textContent=text.length>max?text.slice(0,max-1).join('')+'…':text.join('');
  };
  if(isPptxDiagramComposite(kind)) {
    const {cards}=pptxDiagramComposite(kind,count);
    if(kind==='cycle') {
      draw('ellipse',{cx:150,cy:75,rx:108,ry:56,fill:'none',stroke:accent,'stroke-width':10,opacity:.5});
      draw('path',{d:'M210 12l24 31-38-3z',fill:accent,opacity:.7});
    }
    if(kind==='relationship') draw('path',{d:'M104 75l21-24v16h50V51l21 24-21 24V83h-50v16z',fill:accent,opacity:.6});
    cards.forEach(({x,y,width,height,preset},index)=>card(index,(x+width/2)*300,(y+height/2)*150,width*300,height*150,preset));
  } else if(kind==='hierarchy') {
    const step=282/(count-1),w=Math.min(87,step*.85);
    for(let i=1;i<count;i++) {
      const x=9+step*(i-.5);
      draw('path',{d:'M150 41V64H'+x+'V92',stroke:accent,'stroke-width':2,fill:'none'});
      card(i,x,92,w,34,'rect');
    }
    card(0,150,25,w,34,'rect');
  } else {
    if(kind==='process') draw('path',{d:'M21 38H210V0l69 75-69 75v-38H21z',fill:accent,opacity:.42});
    labels.forEach((_,index)=>{
      const x=(index+.5)*300/count,w=279/count;
      if(kind==='picture') {
        draw('rect',{x:x-w/2,y:9,width:w,height:90,fill:accent,opacity:.15});
        draw('path',{d:'M'+(x-w/2)+' 96l'+(w*.36)+' -52 '+(w*.2)+' 32 '+(w*.18)+' -18 '+(w*.26)+' 38z',fill:accent,opacity:.67});
      }
      card(index,x,kind==='picture'?124:75,w,kind==='picture'?34:60);
    });
  }
  return group;
}

export function slideDiagramPicker(tools:OfficeTools<SlideCommand>, enabled:boolean, pictures:Fields[], theme:Fields,
  create:(layout:Kind,labels:string[])=>SlideCommand) {
  const caption:Caption=['新建图示','New SmartArt'];
  const trigger=tools.action(caption,'network',anchor=>openSlideDiagramPicker(tools,anchor,pictures,theme,
    (layout,labels)=>tools.dispatch(create(layout,labels))),{disabled:!enabled});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}

export function openSlideDiagramPicker(tools:OfficeTools<SlideCommand>, anchor:HTMLElement, pictures:Fields[], theme:Fields,
  submit:(layout:Kind,labels:string[])=>void|Promise<void>) {
  const caption:Caption=['新建图示','New SmartArt'];
  const title=(value:Caption)=>tools.label(value);
  const accent=solidColor(theme.accent1) || '#2477AE';
  const panel=element('div','menu form-popover pptx-diagram-picker');
  panel.setAttribute('aria-label',title(caption));
  const groups=element('div','pptx-diagram-types');
  const tiles=element('div','pptx-diagram-tiles');
  const form=element('form');
  const graphic=element('div','pptx-diagram-preview');
  const heading=element('strong');
  const detail=element('div','pptx-diagram-help');
  const fields=element('div','pptx-diagram-nodes');
  const actions=element('div','actions form-popover-actions');
  const accept=element('button','primary-button',title(['确定','OK']));
  accept.type='submit';
  const cancel=button(title(['取消','Cancel']),()=>close(),undefined,'flat-button');
  const error=element('div','form-popover-error');
  error.setAttribute('role','alert');
  actions.append(cancel,accept);
  form.append(heading,graphic,detail,fields,error,actions);
  const drafts=new Map<Kind,HTMLInputElement[]>();
  const initial=(i:number)=>title(['节点 '+(i+1),'Node '+(i+1)]);
  const picturesReady=pictures.length>=2 && pictures.length<=12;
  const captions=picturesReady?pictures.map(pic=>stringValue(pic.description || pic.title || pic.name)):[initial(0),initial(1)];
  let active=itemAt(entries, 0);
  const values=()=>active.kind==='picture'?captions:(drafts.get(active.kind)??[]).map(entry=>entry.value.trim());
  function paint() {
    const labels=values();
    graphic.replaceChildren(preview(active.kind,labels,accent));
    accept.disabled=active.kind==='picture'?!picturesReady:labels.some(text=>!text);
  }
  function choose(entry:Entry) {
    active=entry;
    const {kind}=entry;
    for(const item of tiles.querySelectorAll<HTMLButtonElement>('button'))
      item.setAttribute('aria-pressed',String(item.dataset.diagramTemplate===kind));
    heading.textContent=title(entry.title);
    detail.textContent=title(entry.use);
    graphic.dataset.diagramPreview=kind;
    fields.replaceChildren();
    error.hidden=true;
    if(kind==='picture') {
      if(!picturesReady) detail.textContent=title(['请先在本页选中 2 至 12 张内嵌图片，再打开此处。','Select 2 to 12 embedded pictures on this slide first.']);
    } else {
      const {min,max}=isPptxDiagramComposite(kind)?pptxDiagramComposites[kind]:{min:2,max:12};
      const add=(_:unknown,i:number)=>{
        const label=i===0?title(['第一个节点','First node']):i===1?title(['第二个节点','Second node']):initial(i);
        const item=input(label,initial(i));
        item.required=true;
        return item;
      };
      const controls=drafts.get(kind)??Array.from({length:entry.count},add);
      drafts.set(kind,controls);
      for(const item of controls) fields.append(field(item.placeholder,item));
      if(min!==max) {
        const buttons=element('div','actions');
        const plus=button(title(['添加节点','Add node']),()=>{controls.push(add(null,controls.length));choose(entry)},undefined,'flat-button');
        const minus=button(title(['移除末项','Remove last']),()=>{controls.pop();choose(entry)},undefined,'flat-button');
        plus.disabled=controls.length>=max;minus.disabled=controls.length<=min;
        buttons.append(minus,plus);
        fields.append(buttons);
      }
    }
    paint();
  }
  function filter(kind:string) {
    for(const item of groups.querySelectorAll<HTMLButtonElement>('button'))
      item.setAttribute('aria-pressed',String(item.dataset.diagramCategory===kind));
    tiles.replaceChildren();
    const choices=entries.filter(entry=>kind==='all'||entry.kind===kind);
    for(const entry of choices) {
      const tile=button(title(entry.title),()=>choose(entry),undefined,'pptx-diagram-tile');
      tile.dataset.diagramTemplate=entry.kind;
      tile.prepend(preview(entry.kind,Array<string>(entry.count).fill(''),accent));
      tiles.append(tile);
    }
    choose(itemAt(choices, 0));
  }
  const all = { kind: 'all', group: ['全部','All'] } as const;
  for(const {kind,group} of [all,...entries]) {
    const choice=button(title(group),()=>filter(kind),undefined,'pptx-diagram-category');
    choice.dataset.diagramCategory=kind;
    groups.append(choice);
  }
  filter(picturesReady?'picture':'all');
  form.addEventListener('input',paint);
  form.addEventListener('submit',event=>{
    event.preventDefault();
    paint();
    if(accept.disabled || form.ariaBusy==='true') return;
    const labels=values();
    form.ariaBusy='true';
    panel.inert=true;
    tools.app.act(async()=>{
      try {
        await submit(active.kind,labels);
        if(panel.isConnected) close();
      } catch(failure) {
        if(!panel.isConnected) throw failure;
        error.textContent=failure instanceof Error?failure.message:String(failure);
        error.hidden=false;
      } finally {
        form.ariaBusy='false';
        panel.inert=false;
      }
    });
  });
  panel.append(groups,tiles,form);
  const close=tools.app.popups.dialog(anchor.getBoundingClientRect(),panel,()=>{
    if(anchor.isConnected && document.activeElement===document.body) anchor.focus({preventScroll:true});
  });
}
