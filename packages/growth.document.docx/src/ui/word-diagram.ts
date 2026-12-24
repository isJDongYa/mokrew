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
import { groupViewport } from './word-grouping.js';
import { element, button } from '@mokrew/workbench/ui/elements';
import { renderWordChart } from './word-chart.js';
import { renderWordInk } from '@mokrew/document/ui/word-ink';
import { appendWordShapeCaption, wordShapeOutline } from './word-shape-geometry.js';
import { renderWordPicture } from './word-picture.js';
import { itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { WordWorkbench } from './word-workbench.js';

const percentage = (ratio: number) => (ratio * 100) + '%';
type Rect = { x: number; y: number; width: number; height: number };
const bounds = (node: Fields): Rect => ({
  x: numeric(node.x), y: numeric(node.y), width: numeric(node.width), height: numeric(node.height),
});
const clip = new Map([
  ['rightArrow', 'polygon(0 25%,72% 25%,72% 0,100% 50%,72% 100%,72% 75%,0 75%)'],
  ['leftArrow', 'polygon(100% 25%,28% 25%,28% 0,0 50%,28% 100%,28% 75%,100% 75%)'],
  ['chevron', 'polygon(0 0,72% 0,100% 50%,72% 100%,0 100%,28% 50%)'],
  ['diamond', 'polygon(50% 0,100% 50%,50% 100%,0 50%)'],
  ['triangle', 'polygon(50% 0,100% 100%,0 100%)'],
]);

function place(node: HTMLElement, item: Rect, parent: Rect) {
  Object.assign(node.style, { position: 'absolute', left: percentage((item.x - parent.x) / parent.width),
    top: percentage((item.y - parent.y) / parent.height), width: percentage(item.width / parent.width),
    height: percentage(item.height / parent.height) });
}

function words(node: Fields, local: Rect, scaleWidth: number) {
  const label = object(node.label);
  const value = stringValue(label.text);
  if (!value) return;
  const labelNode = element('span', 'word-diagram-label', value);
  const written = bounds(object(label.frame));
  if (written.width > 0 && written.height > 0) place(labelNode, written, local);
  else labelNode.style.inset = '4%';
  const alignment = label.alignment === 'l' ? 'start' : label.alignment === 'r' ? 'end' : 'center';
  labelNode.style.textAlign = alignment;
  labelNode.style.alignItems = alignment;
  if (label.color) labelNode.style.color = stringValue(label.color);
  if (label.bold) labelNode.style.fontWeight = 'bold';
  const size = numeric(label.fontSize) || 14;
  labelNode.style.fontSize = (size * 12_700 / scaleWidth * 100) + 'cqw';
  return labelNode;
}

function surfaces(items: Fields[], extent: Rect, scaleWidth: number, picture?: (id: string) => HTMLImageElement): HTMLElement[] {
  return items.flatMap(item => {
    const local = bounds(item);
    if (!local.width || !local.height) return [];
    const node = element('span', 'word-diagram-element');
    place(node, local, extent);
    if (item.modelId) node.dataset.diagramModel = stringValue(item.modelId);
    const rotation = numeric(item.rotation);
    if (rotation || item.flipH || item.flipV) {
      node.style.transform = 'rotate(' + rotation + 'deg) scale(' + (item.flipH ? -1 : 1) + ',' + (item.flipV ? -1 : 1) + ')';
    }
    if (item.kind === 'group') {
      const children = bounds(object(item.padding));
      if (children.width && children.height) node.append(...surfaces(records(item.items), children, scaleWidth, picture));
    } else if (item.kind === 'picture' && picture) {
      const image = picture(stringValue(item.resourceId));
      image.classList.add('word-diagram-picture');
      image.alt = '';
      const frame = renderWordPicture({ crop:item.crop }, image);
      Object.assign(frame.style, { width:'100%',height:'100%' });
      node.append(frame);
    } else if (item.kind === 'chart' || item.kind === 'ink') {
      const drawing = { width:local.width / 12_700, height:local.height / 12_700 };
      const rendered = item.kind === 'chart' ? renderWordChart({ ...drawing, chart:item.model }, '')
        : renderWordInk({ ...drawing, ink:item.model }, '');
      Object.assign(rendered.style, { width:'100%', height:'100%', inlineSize:'100%', blockSize:'100%' });
      node.append(rendered);
    } else if (isList(item.vectorPaths) && item.vectorPaths.length) {
      const ns = 'http://www.w3.org/2000/svg';
      const figure = document.createElementNS(ns, 'svg');
      figure.setAttribute('viewBox', '0 0 ' + local.width + ' ' + local.height);
      figure.setAttribute('aria-hidden', 'true');
      Object.assign(figure.style, { width: '100%', height: '100%', overflow: 'visible' });
      for (const value of item.vectorPaths) {
        const path = document.createElementNS(ns, 'path');
        path.setAttribute('d', stringValue(value));
        path.setAttribute('fill', 'none');
        path.setAttribute('stroke', stringValue(item.stroke) || 'currentColor');
        path.setAttribute('stroke-width', String(numeric(item.strokeWidth) || 6_350));
        figure.append(path);
      }
      node.append(figure);
    } else {
      const shape = element('span', 'word-diagram-shape');
      const form = stringValue(item.geometry);
      shape.dataset.geometry = form;
      const geometry = object(item.geometryDetail);
      const outline = picture || geometry.kind === 'custom' || records(geometry.adjustments).length
        ? wordShapeOutline({ ...item, fill:item.fill ?? 'transparent', stroke:item.stroke ?? 'transparent' }) : undefined;
      if (outline) {
        shape.append(outline);
        if(item.shapeLabel)appendWordShapeCaption(node,item);
      } else if (picture && geometry.kind==='preset' && !geometry.paths) {
        shape.append(element('span','word-diagram-fallback',stringValue(item.name || item.geometry)));
      } else {
        shape.style.backgroundColor = stringValue(item.fill) || 'transparent';
        if (item.stroke && item.stroke !== 'transparent') {
          shape.style.border = 'solid ' + stringValue(item.stroke);
          shape.style.borderWidth = 'max(0.3px,' + (numeric(item.strokeWidth) || 6_350) / scaleWidth * 100 + 'cqw)';
        }
        if (form === 'roundRect') shape.style.borderRadius = '12% / 18%';
        else if (form === 'ellipse') shape.style.borderRadius = '50%';
        else if (clip.has(form)) shape.style.clipPath = clip.get(form) ?? '';
      }
      node.append(shape);
      const content = words(item, local, scaleWidth);
      if (content) node.append(content);
    }
    return [node];
  });
}

export function renderWordDiagram(drawing: Fields, unavailable: string): HTMLElement {
  const content = object(drawing.diagram);
  const frame = element('span', 'word-diagram');
  const width = numeric(drawing.width) || 432;
  const height = numeric(drawing.height) || 252;
  frame.style.width = width + 'pt';
  frame.style.height = height + 'pt';
  const labels = records(content.nodes).filter(node => node.type === 'node' || node.type === 'assistant')
    .map(node => stringValue(node.text)).filter(Boolean);
  const label = stringValue(drawing.alt || drawing.name) || unavailable;
  frame.setAttribute('role', 'img');
  frame.setAttribute('aria-label', labels.length ? label + '. ' + labels.join(' · ') : label);
  const items = records(content.cachedDrawing);
  const scaleWidth = width * 12_700;
  if (items.length) frame.append(...surfaces(items, { x: 0, y: 0, width: scaleWidth, height: height * 12_700 }, scaleWidth));
  else frame.append(element('span', 'word-diagram-fallback', labels.length ? labels.join(' · ') : unavailable));
  return frame;
}

export function renderWordShapeGroup(drawing: Fields, label: string, picture: (id: string) => HTMLImageElement): HTMLElement {
  const group = object(drawing.group);
  const viewport = bounds(object(group.viewport));
  const frame = element('span', 'word-diagram word-shape-group');
  frame.dataset.wordShapeGroup = stringValue(drawing.drawingId ?? drawing.id);
  if (group.kind === 'locked-canvas') frame.dataset.wordLockedCanvas = '';
  if (group.kind === 'word-canvas') {
    frame.dataset.wordCanvas = '';
    frame.style.overflow = 'hidden';
    frame.style.backgroundColor = stringValue(group.fill);
  }
  frame.style.width = (numeric(drawing.width) || 180) + 'pt';
  frame.style.height = (numeric(drawing.height) || 100) + 'pt';
  frame.setAttribute('role', 'img');
  frame.setAttribute('aria-label', stringValue(drawing.alt || drawing.name) || label);
  if (viewport.width > 0 && viewport.height > 0) {
    const items=records(group.items);
    const layers=surfaces(items,viewport,viewport.width,picture);
    if ((group.kind==='shape-group'||group.kind==='word-canvas') && layers.length===1 && items[0]?.kind==='group') {
      function markMembers(parent:HTMLElement,group:Fields,path:string[]) {
        groupViewport.set(parent,bounds(object(group.padding)));
        const members=records(group.items);
        for (const node of parent.querySelectorAll<HTMLElement>(':scope > [data-diagram-model]')) {
          const id=node.dataset.diagramModel;
          const member=members.find(m=>m.modelId===id);
          if(!member||!id||!/^\d+$/u.test(id))continue;
          const address=[...path,id];
          node.dataset.wordGroupChild=address.join('/');
          node.dataset.wordGroupLabel=stringValue(member.name) || stringValue(member.geometry || member.kind)+' '+address.join(' › ');
          if(member.kind==='group')markMembers(node,member,address);
        }
      }
      markMembers(itemAt(layers, 0),items[0],[]);
    }
    frame.append(...layers);
  }
  return frame;
}

export function clearDiagramNode(frame: HTMLElement) {
  delete frame.dataset.wordDiagramNode;
  frame.querySelector('[data-word-node-active]')?.removeAttribute('data-word-node-active');
}

export function bindDiagramNodes(frame: HTMLElement, drawing: Fields, selected: (frame: HTMLElement) => void) {
  const nodes = records(object(drawing.diagram).nodes);
  const models = new Map(nodes.map(node => [stringValue(node.id), node]));
  let wasSelected = false;
  frame.addEventListener('pointerdown', () => { wasSelected = frame.hasAttribute('data-selected') });
  frame.addEventListener('click', event => {
    if (event.defaultPrevented || event.button !== 0 || !frame.hasAttribute('data-selected')) return;
    window.getSelection()?.removeAllRanges();
    frame.focus({ preventScroll: true });
    clearDiagramNode(frame);
    // A presentation shape carries a different id from the editable data node.
    if (wasSelected && event.target instanceof Element) {
      const visual = event.target.closest<HTMLElement>('[data-diagram-model]');
      const model = models.get(visual?.dataset.diagramModel ?? '');
      const source = model?.presentationAssociationId ? models.get(stringValue(model.presentationAssociationId)) : model;
      if (visual && source && (source.type === 'node' || source.type === 'assistant')) {
        visual.dataset.wordNodeActive = '';
        frame.dataset.wordDiagramNode = stringValue(source.id);
      }
    }
    selected(frame);
  });
}

export function wordDiagramRibbon(view: WordWorkbench, drawing: Fields, readOnly: boolean): OfficeTab {
  const tools = view.tools;
  const diagram = object(drawing.diagram);
  const drawingId = stringValue(drawing.drawingId);
  const cache = records(diagram.cachedDrawing).length>0;
  const editable = !readOnly && drawingId;
  const active = records(diagram.nodes).find(node => node.id && node.id === drawing.selectedNodeId);
  const hierarchy = records(diagram.hierarchy);
  const level = (direction: 'promote' | 'demote') => {
    const promote = direction === 'promote';
    const options = hierarchy.filter(node => (!active || active.id === node.id) && node[promote ? 'canPromote' : 'canDemote'] === true).map(node => {
      const name = stringValue(node.title) || tools.label(['空节点', 'Empty node']);
      const label = '  '.repeat(Math.max(0, numeric(node.depth) - 1)) + name;
      return [stringValue(node.id), [label, label]] as const;
    });
    return tools.form(promote ? ['提升层级', 'Promote node'] : ['降低层级', 'Demote node'],
      promote ? 'arrow-up' : 'arrow-down', [{ id: 'nodeId', label: ['节点', 'Node'], options }],
      editable && options.length ? values => ({ kind: 'word.changeDiagramLevel', drawingId, nodeId: values.nodeId, direction }) : undefined);
  };
  const current=hierarchy.find(node=>node.id===active?.id);
  const siblings=current?hierarchy.filter(node=>node.parentId===current.parentId):[];
  const at=current?siblings.indexOf(current):-1;
  const canMove=editable&&current?.canDelete===true;
  const blocked=new Set(current?[current.id]:[]);
  let deepest=numeric(current?.depth);
  for (const item of hierarchy) if (blocked.has(item.parentId)) {
    blocked.add(item.id);
    deepest=Math.max(deepest,numeric(item.depth));
  }
  const parents=hierarchy.filter(item=>!blocked.has(item.id)&&item.id!==current?.parentId&&
    numeric(item.depth)+1+deepest-numeric(current?.depth)<=8).map(node=>{
    const title='  '.repeat(Math.max(0,numeric(node.depth)-1))+(stringValue(node.title)||tools.label(['空节点','Empty node']));
    return [stringValue(node.id),[title,title]] as const;
  });
  const move=<D extends 'later'|'earlier'|'move'>(direction:D)=>({kind:'word.changeDiagramLevel' as const,direction,nodeId:stringValue(current?.id),drawingId});
  const local=(['process','flow','mind'] as const).find(layout=>drawing.name==='Mokrew '+layout&&
    /(?:^|\/)diagrams\/mokrew-/u.test(stringValue(object(diagram.parts).data)));
  const limited=!local&&!hierarchy.length&&!diagram.canAppendNode;
  const notice=limited?element('span','word-diagram-notice',tools.label(['保留源图示，无法调整结构','Source preserved. Layout editing unavailable.'])):undefined;
  if(notice)notice.setAttribute('role','status');
  return { ...tools.tab('word-diagram', ['SmartArt 设计', 'SmartArt Design'],
    tools.group(['图形', 'Diagram'],
      local?wordDiagramEditor(view,local,'',readOnly,drawing):notice,
      tools.form(['编辑节点文字', 'Edit node text'], 'pencil', [{ id: 'text', label: ['节点文字', 'Node text'], value: stringValue(active?.text) }],
        editable && active ? values => ({ kind: 'word.updateDiagram', drawingId, nodes: [{ id: stringValue(active.id), text: values.text }] }) : undefined),
      tools.form(['添加节点', 'Add node'], 'plus', [{ id: 'text', label: ['节点文字', 'Node text'] }],
        editable && diagram.canAppendNode === true ? values => ({ kind: 'word.insertDiagramNode', drawingId, text: values.text }) : undefined),
      tools.command(['刷新图形', 'Refresh drawing'], 'rotate-cw', editable && cache
        ? { kind: 'word.refreshDiagramDrawing', drawingId } : undefined)),
    ...(hierarchy.length ? [
      tools.group(['层级', 'Hierarchy'], level('promote'), level('demote'),
        tools.form(['添加子节点','Add child'],'plus',[{id:'text',label:['节点文字','Node text']}],
          editable&&current?.canInsertChild?values=>({kind:'word.insertDiagramNode',drawingId,nodeId:stringValue(current.id),position:'child',text:values.text}):undefined),
        tools.command(['删除节点','Remove node'],'trash-2',canMove?{kind:'word.deleteDiagramNode',drawingId,nodeId:stringValue(current?.id)}:undefined)),
      tools.group(['顺序','Order'],
        tools.command(['节点前移','Move earlier'],'arrow-up',canMove&&at>0?move('earlier'):undefined),
        tools.command(['节点后移','Move later'],'arrow-down',canMove&&at<siblings.length-1?move('later'):undefined),
        tools.form(['移动分支','Move branch'],'move',[{id:'parentId',label:['新父节点','New parent'],options:parents}],
          canMove&&parents.length?values=>({...move('move'),parentId:values.parentId}):undefined)),
    ] : [])),
  contextual: true };
}

type DiagramLayout='process'|'flow'|'mind';
const diagramLabels:Record<DiagramLayout,Caption>={process:['SmartArt','SmartArt'],flow:['流程图','Flowchart'],mind:['思维导图','Mind map']};
type DiagramEntry={text:string;depth:number;shape:string};

function editableEntries(drawing:Fields):DiagramEntry[]{
  const data=object(drawing.diagram);
  const nodes=records(data.nodes),links=records(data.connections).filter(link=>link.type==='parent-of');
  const result:DiagramEntry[]=[];
  const seen=new Set<unknown>();
  const walk=(id:unknown,depth:number)=>{
    if(!id||seen.has(id)||depth>4)return;
    seen.add(id);
    for(const link of links.filter(edge=>edge.sourceId===id).sort((a,b)=>numeric(a.sourceOrder)-numeric(b.sourceOrder))){
      const node=nodes.find(n=>n.id===link.destinationId);
      if(!node||seen.has(node.id))continue;
      result.push({text:stringValue(node.text),depth,shape:stringValue(node.geometry)||'roundRect'});
      walk(node.id,depth+1);
    }
  };
  walk(nodes.find(node=>node.type==='document')?.id,0);
  return result;
}

export function wordDiagramEditor(view:WordWorkbench,layout:DiagramLayout,afterParagraphId:string,disabled:boolean,drawing?:Fields){
  const {tools}=view;
  const name=diagramLabels[layout];
  const L=(zh:string,en:string)=>tools.label([zh,en]);
  return tools.action(drawing?['文本窗格','Text pane']:name,layout==='mind'?'network':layout==='flow'?'workflow':'list-tree',anchor=>{
    tools.app.popups.closeAll();
    const dialog=element('dialog','word-settings word-diagram-editor');
    const form=element('form');
    dialog.setAttribute('aria-label',tools.label(name));
    let kind=layout,mind=layout==='mind',flow=layout==='flow';
    const defaults=mind?[L('中心主题','Main topic'),L('分支一','Topic 1'),L('分支二','Topic 2')]:
      [L('开始','Start'),flow?L('确认','Decision'):L('处理','Process'),L('结束','End')];
    const items:DiagramEntry[]=drawing?editableEntries(drawing):defaults.map((text,i)=>({text,depth:mind&&i?1:0,
      shape:flow?i===1?'diamond':'ellipse':'roundRect'}));
    const preview=element('div','word-diagram-preview'),list=element('div','word-diagram-inputs');
    const status=element('div','word-settings-error');status.setAttribute('role','alert');
    const actions=element('div','word-settings-footer');
    const accept=element('button','primary-button',drawing?L('更新','Update'):L('插入','Insert'));accept.type='submit';
    const btn=(label:string,fn:()=>void,locked=false)=>{
      const b=button(label,fn);b.disabled=locked;b.type='button';return b;
    };
    const move=(from:number,to:number)=>{
      if(from===to||from<0||to<0||to>=items.length)return;
      const [item]=items.splice(from,1);
      if(item){items.splice(to,0,item);paint(to)}
    };
    function refresh(){
      add.disabled=items.length>=18;
      const valid=items.length>=2&&items.every((item,i)=>item.text.trim()&&(!mind||
        (i===0?item.depth===0:item.depth>=1&&item.depth<=Math.min(4,itemAt(items, i-1).depth+1))));
      status.textContent=valid?'':L('至少填写两个节点，请检查层级和空白文字。','Enter at least two nodes and check levels and text.');
      accept.disabled=!valid;
      preview.classList.toggle('tree',mind);
      preview.replaceChildren(...items.map((item,i)=>{
        const card=element('span','',item.text);card.dataset.shape=item.shape;
        if(mind)card.style.marginInlineStart=item.depth*28+'px';
        if(!mind) {
          card.dataset.diagramIndex=String(i);
          card.title=L('拖至另一节点调整顺序','Drag to another node to reorder');
          card.onpointerdown=event=>{
            if(event.button!==0)return;
            event.preventDefault();
            card.setPointerCapture(event.pointerId);
            const destination=(x:number)=>[...preview.children].findIndex(n=>{
              const rect=n.getBoundingClientRect();return x>=rect.left&&x<rect.right;
            });
            const clear=()=>{
              card.removeAttribute('data-moving');
              for(const n of preview.children)n.removeAttribute('data-target');
              card.onpointermove=card.onpointerup=card.onlostpointercapture=null;
            };
            card.dataset.moving='';
            card.onpointermove=e=>{
              const to=destination(e.clientX);
              [...preview.children].forEach((n,index)=>n.toggleAttribute('data-target',index===to&&i!==to));
            };
            card.onlostpointercapture=clear;
            card.onpointerup=e=>{
              clear();
              const rect=preview.getBoundingClientRect();
              if(e.clientY>=rect.top&&e.clientY<rect.bottom)move(i,destination(e.clientX));
            };
          };
        }
        if(i)card.dataset.connector=mind?'↳':'→';return card;
      }));
    }
    function paint(index=0){
      list.replaceChildren(...items.map((item,i)=>{
        const row=element('div');
        row.style.paddingInlineStart=item.depth*12+'px';
        const text=element('input');text.value=item.text;text.maxLength=120;
        text.setAttribute('aria-label',L('节点文字 ','Node text ')+(i+1));text.onchange=text.oninput=()=>{item.text=text.value;refresh()};
        row.append(text);
        if(flow){
          const shape=element('select');shape.setAttribute('aria-label',L('形状 ','Shape ')+(i+1));
          for(const [value,label] of [['rect',L('处理','Process')],['diamond',L('判断','Decision')],['ellipse',L('起止','Terminator')],['roundRect',L('圆角矩形','Rounded rectangle')]] as const)
            shape.add(new Option(label,value));
          shape.value=item.shape;shape.onchange=()=>{item.shape=shape.value;refresh()};row.append(shape);
        }
        const reorder=(delta:number)=>move(i,i+delta);
        if(mind)row.append(btn(L('提升','Promote'),()=>{item.depth--;paint(i)},item.depth<2),
          btn(L('降低','Demote'),()=>{item.depth++;paint(i)},!i||item.depth>=Math.min(4,itemAt(items, i-1).depth+1)));
        row.append(btn('↑',()=>reorder(-1),i<=(mind?1:0)),btn('↓',()=>reorder(1),i===items.length-1||mind&&!i),
          btn(L('删除','Remove'),()=>{items.splice(i,1);paint(Math.max(0,i-1))},mind&&!i||items.length<=2));
        return row;
      }));
      refresh();
      list.querySelectorAll('input')[index]?.focus();
    }
    const add=btn(L('添加节点','Add node'),()=>{
      if(items.length>=18)return;
      items.push({text:'',depth:mind?1:0,shape:flow?'rect':'roundRect'});paint(items.length-1);
    });
    actions.append(add,btn(L('取消','Cancel'),()=>dialog.close()),accept);
    form.append(element('h2','',tools.label(name)));
    if(!drawing&&layout==='process'){
      const choice=element('select');
      choice.setAttribute('aria-label',L('图示布局','Diagram layout'));
      choice.add(new Option(L('基本流程','Basic process'),'process'));
      for(const option of ['flow','mind'] as const)choice.add(new Option(tools.label(diagramLabels[option]),option));
      choice.onchange=()=>{
        if(choice.value!=='process' && choice.value!=='flow' && choice.value!=='mind')return;
        kind=choice.value;
        mind=kind==='mind';flow=kind==='flow';
        items.forEach((item,i)=>{
          item.depth=mind&&i?1:0;
          item.shape=flow?(i===0||i===items.length-1?'ellipse':'diamond'):'roundRect';
        });
        paint();
      };
      form.append(choice);
    }
    form.append(preview,list,status,actions);dialog.append(form);
    form.onsubmit=event=>{
      event.preventDefault();if(accept.disabled)return;
      accept.disabled=true;
      tools.app.act(async()=>{
        try{
          await tools.dispatch({...drawing?{kind:'word.editLocalDiagram',drawingId:stringValue(drawing.drawingId)}:
            {kind:'word.insertDiagram',afterParagraphId},layout:kind,items:structuredClone(items)});
          dialog.close();
        }finally{accept.disabled=false}
      });
    };
    dialog.onclose=()=>{dialog.remove();if(anchor.isConnected)anchor.focus({preventScroll:true})};
    document.body.append(dialog);dialog.showModal();paint();
  },{disabled});
}
