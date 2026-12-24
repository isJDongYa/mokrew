import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { wordShapeTextNode } from '../../ast/shapeLabel.js';
import { drawingIdentity } from './wordNativeVersions.js';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { cloneOoxmlNode } from './wordDocumentEditor.part03.js';
import { ensureIgnorableNamespace, ensureNamespace, findAncestor, findParent, isWord, removeNode, unqualifiedAttribute } from './wordDocumentEditor.part09.js';

type Xml = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Rect = { x: number; y: number; width: number; height: number };
type Context = { root: Xml; body: Xml; wordNamespace: string };
type SectionOrigin = {section:number;left:number;top:number};
export const groupOrigins=Symbol('DOCX grouping coordinate origins');
type Command = { kind: string; drawingIds?: string[]; drawingId?: string; operation?: string; parentIds?:string[]; deltaX?:number; deltaY?:number;
  [groupOrigins]?:ReadonlyMap<string,SectionOrigin> };
type FloatingShape = {
  drawing: Xml; anchor: Xml; data: Xml; shape: Xml; identity: Xml; position: Rect; z: number; coordinateSpace: string;
};

const grouped = 'word.groupShapes';
const ungrouped = 'word.ungroupShapes';
const transformMembers = 'word.transformGroupMembers';
const wpg = ns.wordprocessingGroup;
const wsh = ns.wordprocessingShape;
const foreground = new Set<string>([wsh, ns.picture, ns.strictPicture, wpg]);
const placement = new Set<string>([ns.wordprocessingDrawing, ns.strictWordprocessingDrawing]);

export const isWordShapeGroupCommand = (command: Command) => command.kind === grouped || command.kind === ungrouped || command.kind===transformMembers;
const child = (node: Xml | undefined, local: string): Xml | undefined => (node && childOoxmlElements(node, undefined, local)[0]) as Xml;
const children = (node: Xml): Xml[] => childOoxmlElements(node, undefined, undefined);
const attr = (node: Xml | undefined, local: string): string | undefined => getOoxmlAttribute(node, undefined, local);
const set = (node: Xml, local: string, value: string | number | undefined) =>
  setOoxmlAttribute(node, ooxmlName('', local, ''), value === undefined ? undefined : String(value));
const scalar = (value?: string): number => /^-?\d+$/u.test(value ?? '') && Number.isSafeInteger(Number(value)) ? Number(value) : NaN;
const boolean = (input?: string): boolean => input === '1' || input === 'true' || input === 'on';
const newNode = (prefix: string, name: string, namespace: string, attrs: Record<string,string | number> = {}, contents: Xml[] = []): Xml =>
  ({ kind:'element', name:ooxmlName(prefix,name,namespace),
    attributes:Object.entries(attrs).map(([key,value])=>unqualifiedAttribute(key,String(value))), children:contents });
const xmlText = (node?: Xml): string => node?.children.flatMap(item=>item.kind==='text' ? [item.value] : []).join('') ?? '';
const point = (entity: Xml | undefined, name: string, horizontal: string, vertical: string) => {
  const node = child(entity,name);
  return [scalar(attr(node,horizontal)),scalar(attr(node,vertical))] as const;
};

function drawingPlacement(drawing: Xml): FloatingShape | undefined {
  const anchor = children(drawing).find(item=>placement.has(item.name.namespaceUri) && item.name.localName==='anchor');
  const identity = child(anchor,'docPr');
  const data = child(child(anchor,'graphic'),'graphicData');
  const shape = data && children(data).find(item=>foreground.has(item.name.namespaceUri));
  const h = child(anchor,'positionH'), v=child(anchor,'positionV');
  const bases = [attr(h,'relativeFrom'),attr(v,'relativeFrom')];
  const wrap = anchor && children(anchor).find(node=>['wrapNone','wrapSquare','wrapTopAndBottom'].includes(node.name.localName));
  if (!anchor || !identity || !data || !shape || boolean(attr(anchor,'locked')) || boolean(attr(anchor,'simplePos'))
    || !(bases.every(base=>base==='page' || base==='margin') || bases[0]==='column' && bases[1]==='paragraph') || !wrap) return;
  const [width,height] = point(anchor,'extent','cx','cy');
  const x = scalar(xmlText(child(h,'posOffset'))), y = scalar(xmlText(child(v,'posOffset')));
  if (![x,y,width,height].every(Number.isSafeInteger) || !(width>0 && height>0)) return;
  return { drawing,anchor,data,shape,identity,position:{x,y,width,height},z:scalar(attr(anchor,'relativeHeight')) || 0,
    coordinateSpace:[...bases,wrap.name.localName,boolean(attr(anchor,'behindDoc'))].join(':') };
}

function drawingTransform(shape: Xml) {
  const props = child(shape, shape.name.namespaceUri === wpg ? 'grpSpPr' : 'spPr');
  return child(props,'xfrm');
}

function setBox(transform: Xml, position: Rect): void {
  const origin = child(transform,'off');
  const extent = child(transform,'ext');
  if (!origin || !extent) throw new Error('图形缺少原生位置和尺寸');
  set(origin,'x',Math.round(position.x)); set(origin,'y',Math.round(position.y));
  set(extent,'cx',Math.round(position.width)); set(extent,'cy',Math.round(position.height));
}

function pictureIdentity(node: Xml) {
  return child(child(node,'nvPicPr'),'cNvPr');
}

function leafIdentity(node: Xml, fallback?: Xml): Xml | undefined {
  const shapes = node.name.namespaceUri === wsh || node.name.namespaceUri === wpg;
  if (!shapes) return pictureIdentity(node);
  const current = child(node,'cNvPr');
  if (current || !fallback) return current;
  const original = cloneOoxmlNode(fallback);
  const properties: Xml = { ...original, name:ooxmlName(node.name.prefix,'cNvPr',node.name.namespaceUri) };
  node.children.unshift(properties);
  return properties;
}

// An anchored picture has two independent sets of nonvisual properties
// (wp:docPr and pic:cNvPr). A grouped picture only has pic:cNvPr. Present
// the frame's label there and keep differing source labels in a scoped
// extension until the picture becomes independent again.
const pictureLabels='urn:mokrew:word:picture-labels:1';
const labels=['name','title','descr'] as const;
function groupPicture(frame:FloatingShape,picture:Xml,identity:Xml) {
  const ns=frame.data.name.namespaceUri;
  if (labels.some(key=>attr(frame.identity,key)!==attr(identity,key))) {
    let list=child(identity,'extLst');
    if (!list) {
      list=newNode('a','extLst',ns,{});
      identity.children.push(list);
    }
    const source=newNode('mk','picture',pictureLabels,{});
    for (const key of labels) {
      set(source,key,attr(identity,key));
      set(identity,key,attr(frame.identity,key));
    }
    list.children.push(newNode('a','ext',ns,{uri:pictureLabels},[source]));
  }
  const lock=child(child(frame.anchor,'cNvGraphicFramePr'),'graphicFrameLocks');
  if (boolean(attr(lock,'noChangeAspect'))) {
    const properties=childAt(childAt(picture,'nvPicPr'),'cNvPicPr');
    let own=child(properties,'picLocks');
    if (!own) {
      own=newNode('a','picLocks',ns,{});
      properties.children.unshift(own);
    }
    set(own,'noChangeAspect','1');
  }
}

function releasePicture(identity:Xml) {
  const list=child(identity,'extLst');
  if (!list) return identity;
  const entry=children(list).find(e=>e.name.localName==='ext' && attr(e,'uri')===pictureLabels);
  const source=child(entry,'picture');
  if (!entry || !source || source.name.namespaceUri!==pictureLabels) return identity;
  list.children.splice(list.children.indexOf(entry),1);
  if (!list.children.length) identity.children.splice(identity.children.indexOf(list),1);
  const frame=cloneOoxmlNode(identity as OoxmlXmlNode);
  for (const key of labels) set(identity,key,attr(source,key));
  return frame;
}

function frameSource(frame: FloatingShape, drawingPart: Xml, box: Rect, id: string, name: string, z: number, alternate?: Xml): Xml {
  const output = cloneOoxmlNode(frame.drawing as OoxmlXmlNode);
  const anchor = children(output as Xml).find(node=>placement.has(node.name.namespaceUri) && node.name.localName==='anchor');
  if (!anchor) throw new Error('缺少浮动对象锚点');
  const identity = childAt(anchor,'docPr');
  set(anchor,'relativeHeight',z);
  if (!alternate && drawingPart.name.namespaceUri===wpg) {
    // A frame lock on the first picture must not leak to its siblings.
    const lock=child(child(anchor,'cNvGraphicFramePr'),'graphicFrameLocks');
    if (lock) set(lock,'noChangeAspect',undefined);
  }
  anchor.attributes = anchor.attributes.filter(item=>!drawingIdentity(anchor,item.name));
  const attributes = alternate?.attributes ?? [];
  set(identity,'id',id); set(identity,'name',name);
  identity.children = alternate ? (cloneOoxmlNode(alternate as OoxmlXmlNode) as OoxmlXmlElement).children : [];
  for (const property of ['title','descr']) {
    set(identity,property,attributes.find(value=>value.name.localName===property)?.value);
  }
  const extent = childAt(anchor,'extent');
  set(extent,'cx',Math.round(box.width)); set(extent,'cy',Math.round(box.height));
  for (const [axis,offset] of [['H',box.x],['V',box.y]] as const) {
    const base = childAt(childAt(anchor,'position'+axis),'posOffset');
    base.children = [{kind:'text',value:String(Math.round(offset))}];
  }
  const data = childAt(childAt(anchor,'graphic'),'graphicData');
  set(data,'uri',drawingPart.name.namespaceUri);
  data.children = [drawingPart];
  return output as Xml;
}

function bindShapeNamespaces(root: Xml): void {
  function visit(node: Xml, inherited: Map<string,string>) {
    const scope = new Map(inherited);
    for (const {name,value} of node.attributes) if (name.namespaceUri === ns.xmlns) {
      scope.set(name.localName === 'xmlns' ? '' : name.localName,value);
    }
    const names = [node.name,...node.attributes.map(attribute=>attribute.name).filter(name=>name.prefix)];
    for (const name of names) {
      const prefix = name.prefix || '';
      if (!name.namespaceUri || name.namespaceUri===ns.xmlns || prefix==='xml' || scope.get(prefix)===name.namespaceUri) continue;
      if (prefix) ensureNamespace(node,prefix,name.namespaceUri);
      else setOoxmlAttribute(node,ooxmlName(undefined,'xmlns',ns.xmlns),name.namespaceUri);
      scope.set(prefix,name.namespaceUri);
    }
    for (const child of children(node)) visit(child,scope);
  }
  visit(root,new Map<string, string>());
}

function childAt(node: Xml, name: string): Xml {
  const result = child(node,name);
  if (!result) throw new Error('图形缺少原生 ' + name);
  return result;
}

function wordGroupPrefix(root: Xml): string {
  const current = root.attributes.find(({name,value}) => name.namespaceUri === ns.xmlns && name.prefix === 'xmlns' && value === wpg);
  if (current) return current.name.localName;
  let prefix = 'wpg';
  let alternative = 2;
  while (getOoxmlAttribute(root,ns.xmlns,prefix) !== undefined) prefix = 'wpg' + alternative++;
  return prefix;
}

function nativeId(source: string | undefined): string | undefined {
  const id = scalar(source);
  return id>0 && id<=4294967295 ? String(id) : undefined;
}

function allocateId(live: Set<string>, requested?: string): string {
  let id = requested && !live.has(requested) ? requested : undefined;
  if (!id) {
    let candidate=1;
    while (live.has(String(candidate))) candidate++;
    id=String(candidate);
  }
  live.add(id);
  return id;
}

function eligible(context: Context, frame: FloatingShape): boolean {
  const shape = frame.shape;
  if (!drawingTransform(shape) || findAncestor(context.root,frame.drawing as OoxmlXmlNode,(node:Xml)=>isWord(node,'txbxContent'))) return false;
  if (shape.name.namespaceUri === wsh) return !child(shape,'linkedTxbx') && (!child(shape,'txbx') || !!wordShapeTextNode(shape));
  return foreground.has(shape.name.namespaceUri);
}

// Inspect the selected subtree, including locked descendants of nested groups.
export function checkDrawingLocks(root: Xml, operations: string[]) {
  const pending=[root];
  while(pending.length) {
    const item=pending.pop();
    if (!item) break;
    if(['spLocks','picLocks','grpSpLocks','graphicFrameLocks','cxnSpLocks'].includes(item.name.localName)
        && operations.some(key=>boolean(attr(item,key)))) throw new Error('绘图成员已锁定，无法执行此操作');
    for(const nested of children(item))pending.push(nested);
  }
}

// Page and margin coordinates are both absolute for a fixed section.
// Resolve the section margins from the parsed AST, never from a request.
// A mirrored spread needs the actual page parity and is deliberately kept
// separate until both placements can be expressed in the same coordinates.
type PageSection={startBlockIndex:number;endBlockIndex:number;pageLayout:{
  margins:{left:number;top:number};gutter?:number;rightToLeftGutter?:boolean}};
export function bindGroupOrigins(word:{sections:readonly PageSection[];blocks:readonly {type:string;drawingId?:string}[];
  settings?:{mirrorMargins?:boolean;gutterAtTop?:boolean;flags?:Record<string,boolean>}},command:Command) {
  const origins=new Map<string,SectionOrigin>(),selected=new Set(command.drawingIds);
  if(word.settings?.mirrorMargins)return origins;
  for(const [section,part] of word.sections.entries()){
    const {margins,gutter=0,rightToLeftGutter}=part.pageLayout;
    const left=Math.max(0,margins.left)+(rightToLeftGutter||word.settings?.gutterAtTop?0:Math.max(0,gutter));
    const top=Math.abs(margins.top)+(word.settings?.gutterAtTop?Math.max(0,gutter):0);
    if(!Number.isFinite(left)||!Number.isFinite(top))continue;
    for(let i=part.startBlockIndex;i<part.endBlockIndex;i++){
      const id=word.blocks[i]?.drawingId;
      if(id&&selected.has(id))origins.set(id,{section,left:Math.round(left*12700),top:Math.round(top*12700)});
    }
  }
  return origins;
}

function inCommonSpace(frames:FloatingShape[],command:Command) {
  const first=itemAt(frames, 0);
  if(frames.every(f=>f.coordinateSpace===first.coordinateSpace))return frames;
  const [baseX,baseY,wrap,behind]=first.coordinateSpace.split(':');
  const origin=command[groupOrigins]?.get(attr(first.identity,'id') ?? '');
  return frames.map(frame=>{
    const [x,y,mode,layer]=frame.coordinateSpace.split(':');
    const current=command[groupOrigins]?.get(attr(frame.identity,'id') ?? '');
    if(!origin||current?.section!==origin.section||wrap!==mode||behind!==layer||
        ![baseX,baseY,x,y].every(axis=>axis==='page'||axis==='margin'))
      throw new Error('请选择同一节中环绕、图层和定位方式可换算的浮动图形');
    return {...frame,position:{...frame.position,
      x:frame.position.x+(x==='margin'?current.left:0)-(baseX==='margin'?origin.left:0),
      y:frame.position.y+(y==='margin'?current.top:0)-(baseY==='margin'?origin.top:0)}};
  });
}
const groupParts=(shape:Xml)=>children(shape).filter(node=>!['cNvPr','cNvGrpSpPr','grpSpPr','extLst'].includes(node.name.localName));

function editMembers(context:Context,drawings:Xml[],command:Command) {
  const active=activeWordElements(context as Parameters<typeof activeWordElements>[0]);
  const targets=drawings.flatMap(drawing=>{
    if(!active.has(drawing))return [];
    const anchor=children(drawing).find(item=>placement.has(item.name.namespaceUri)&&['anchor','inline'].includes(item.name.localName));
    if(!anchor||boolean(attr(anchor,'locked'))||attr(child(anchor,'docPr'),'id')!==command.drawingId)return [];
    const data=child(child(anchor,'graphic'),'graphicData');
    if (!data) return [];
    const elements=children(data);
    return elements.filter(n=>n.name.namespaceUri===wpg&&n.name.localName==='wgp' ||
      n.name.namespaceUri===ns.wordprocessingCanvas&&n.name.localName==='wpc'&&elements.length===1&&attr(data,'uri')===ns.wordprocessingCanvas);
  });
  const path=command.parentIds??[];
  if(targets.length!==1||!Array.isArray(path)||path.length>64||path.some(id=>!nativeId(id)))
    throw new Error('请选择当前文稿内的单一图形组及其父级路径');
  let scope=itemAt(targets, 0);
  for(const id of [...path,undefined]){
    const locks=child(scope,'cNvGrpSpPr');
    if(locks)checkDrawingLocks(locks,['noSelect',command.operation?.endsWith('clockwise')?'noRot':'noMove']);
    if(id===undefined)break;
    const nested=groupParts(scope).filter(p=>p.name.namespaceUri===wpg&&p.name.localName===(scope.name.namespaceUri===ns.wordprocessingCanvas?'wgp':'grpSp')&&attr(leafIdentity(p),'id')===id);
    if(nested.length!==1)throw new Error('组内父对象已更改，请重新选择');
    scope=itemAt(nested, 0);
  }
  transformChildren(groupParts(scope).filter(n=>foreground.has(n.name.namespaceUri)&&drawingTransform(n)),command);
}

function transformChildren(parts:Xml[],command:Command) {
  const ids=command.drawingIds;
  if (!Array.isArray(ids) || !ids.length || ids.length!==new Set(ids).size || ids.some(id=>typeof id!=='string'||!id))
    throw new Error('请选择要修改的组内对象');
  const members=ids.map(id=>{
    const matching=parts.filter(part=>attr(leafIdentity(part),'id')===id);
    if (matching.length!==1) throw new Error('组内对象已更改，请重新选择');
    checkDrawingLocks(itemAt(matching, 0),['noSelect',command.operation?.endsWith('clockwise')?'noRot':'noMove']);
    const transform=drawingTransform(itemAt(matching, 0));
    if (!transform) throw new Error('组内对象缺少几何尺寸');
    const [x,y]=point(transform,'off','x','y');
    const [width,height]=point(transform,'ext','cx','cy');
    if (![x,y,width,height].every(Number.isSafeInteger)||width<=0||height<=0) throw new Error('组内对象缺少几何尺寸');
    return {transform,x,y,width,height};
  });
  const operation=command.operation;
  if (operation==='move') {
    const {deltaX,deltaY}=command;
    if (deltaX===undefined || deltaY===undefined || !Number.isSafeInteger(deltaX) || !Number.isSafeInteger(deltaY))
      throw new Error('请提供组内坐标系中的整数位移');
    for (const item of members) {
      item.x+=deltaX;
      item.y+=deltaY;
      if (!Number.isSafeInteger(item.x) || !Number.isSafeInteger(item.y)) throw new Error('组内坐标超出范围');
    }
    for (const item of members) setBox(item.transform,item);
    return;
  }
  if (operation==='clockwise' || operation==='counterclockwise') {
    for (const item of members) {
      const degrees=scalar(attr(item.transform,'rot')??'0')+(operation==='clockwise'?90:-90)*60000;
      if (!Number.isSafeInteger(degrees)) throw new Error('组内对象的旋转角度无效');
      set(item.transform,'rot',((degrees%21600000)+21600000)%21600000);
    }
    return;
  }
  if (!operation || !['left','right','top','bottom','center','middle','distributeX','distributeY'].includes(operation))
    throw new Error('请选择对齐或分布方式');
  const distribute=operation.startsWith('distribute');
  if (members.length<(distribute?3:2)) throw new Error('所选的组内对象数量不足');
  const axis=['left','right','center','distributeX'].includes(operation)?'x':'y';
  const size=axis==='x'?'width':'height';
  members.sort((a,b)=>a[axis]-b[axis]);
  const first=itemAt(members, 0)[axis], last=Math.max(...members.map(i=>i[axis]+i[size]));
  const gap=(last-first-members.reduce((sum,i)=>sum+i[size],0))/(members.length-1);
  const scale=operation==='center'||operation==='middle' ? .5 : operation==='right'||operation==='bottom'?1:0;
  let offset=first;
  for(const item of members){
    item[axis]=distribute?offset:first+(last-first-item[size])*scale;
    setBox(item.transform,item);
    offset+=item[size]+gap;
  }
}

export function writeWordShapeGrouping(context: Context, command: Command): void {
  const drawingNs = [ns.wordprocessingDrawing,ns.strictWordprocessingDrawing];
  const drawings = [ns.wordprocessingml,ns.strictWordprocessingml].flatMap(namespace=>
    findOoxmlElements(context.body,namespace,'drawing'));
  if(command.kind===transformMembers)return editMembers(context,drawings,command);
  const used = new Set<string>(drawingNs.flatMap(namespace=>findOoxmlElements(context.body,namespace,'docPr'))
    .flatMap(node=>nativeId(attr(node,'id')) ?? []));
  const listed = drawings.flatMap(drawing=>drawingPlacement(drawing) ?? []);
  const find = (id: string): FloatingShape => {
    const matches = listed.filter(frame=>attr(frame.identity,'id')===id && eligible(context,frame));
    if (matches.length!==1) throw new Error('请选用位置可确定、锚点未锁定的浮动形状或图片');
    return itemAt(matches, 0);
  };
  if (command.kind === grouped) {
    const ids=command.drawingIds;
    if (!Array.isArray(ids) || ids.length<2 || ids.length>64 || new Set(ids).size!==ids.length || ids.some(id=>!nativeId(id))) {
      throw new TypeError('请选择至少两个不同的浮动图形');
    }
    const members = inCommonSpace(ids.map(find).sort((first,last)=>first.z-last.z || drawings.indexOf(first.drawing)-drawings.indexOf(last.drawing)),command);
    for(const item of members)checkDrawingLocks(item.shape,['noSelect','noGrp','noMove']);
    if (itemAt(members, 0).coordinateSpace.startsWith('column:paragraph:')) {
      const paragraph=(member:FloatingShape)=>findAncestor(context.root,member.drawing as OoxmlXmlNode,(node:Xml)=>isWord(node,'p'));
      const owner=paragraph(itemAt(members, 0));
      if (!owner || members.some(member=>paragraph(member)!==owner)) {
        throw new Error('相对于栏和段落定位的对象需要锚定到同一段落');
      }
    }
    const groupId=allocateId(used);
    const left=Math.min(...members.map(item=>item.position.x));
    const top=Math.min(...members.map(item=>item.position.y));
    const width=Math.max(...members.map(item=>item.position.x+item.position.width))-left;
    const height=Math.max(...members.map(item=>item.position.y+item.position.height))-top;
    const head=itemAt(members, 0);
    const namespace = head.data.name.namespaceUri;
    const prefix = wordGroupPrefix(context.root);
    ensureIgnorableNamespace(context.root,prefix,wpg);
    const transform=newNode('a','xfrm',namespace,{},[
      newNode('a','off',namespace,{ x:0,y:0 }),newNode('a','ext',namespace,{ cx:width,cy:height }),
      newNode('a','chOff',namespace,{ x:0,y:0 }),newNode('a','chExt',namespace,{ cx:width,cy:height }),
    ]);
    const nested = members.map(frame=>{
      const node = cloneOoxmlNode(frame.shape);
      if ((node).name.namespaceUri===wpg) (node).name=ooxmlName((node).name.prefix,'grpSp',wpg);
      const identity=leafIdentity(node,frame.identity);
      if (identity) {
        set(identity,'id',attr(frame.identity,'id'));
        if (identity===pictureIdentity(node)) groupPicture(frame,node,identity);
      }
      const transform = drawingTransform(node);
        if (!transform) throw new Error('组内对象缺少几何尺寸');
        setBox(transform,{...frame.position,x:frame.position.x-left,y:frame.position.y-top});
      bindShapeNamespaces(node);
      return node;
    });
    const group=newNode(prefix,'wgp',wpg,{},[
      newNode(prefix,'cNvGrpSpPr',wpg),newNode(prefix,'grpSpPr',wpg,{},[transform]),...nested,
    ]);
    ensureNamespace(group,'a',namespace);
    const output=frameSource(head,group,{x:left,y:top,width,height},groupId,'Group ' + groupId,itemAt(members, members.length - 1).z);
    const parent=findParent(context.root,head.drawing as OoxmlXmlNode);
    if (!parent) throw new Error('无法定位组合的原生锚点');
    parent.children.splice(parent.children.indexOf(head.drawing as OoxmlXmlNode),1,output as OoxmlXmlNode);
    for (const tail of members.slice(1)) removeNode(context.root,tail.drawing as OoxmlXmlNode);
    return;
  }
  const group=find(command.drawingId ?? '');
  if (group.shape.name.namespaceUri!==wpg || group.shape.name.localName!=='wgp') throw new Error('请选择可以取消组合的图形组');
  const transform=drawingTransform(group.shape);
  const [innerX,innerY]=point(transform,'chOff','x','y');
  const [innerW,innerH]=point(transform,'chExt','cx','cy');
  const parts=groupParts(group.shape);
  if (!parts.length || ![innerX,innerY,innerW,innerH].every(Number.isSafeInteger) || !(innerW>0 && innerH>0)
    || parts.some(node=>!foreground.has(node.name.namespaceUri) || !drawingTransform(node))) throw new Error('此组含有暂时无法拆分的对象');
  const scaleX=group.position.width/innerW, scaleY=group.position.height/innerH;
  const turn=scalar(attr(transform,'rot'))||0;
  checkDrawingLocks(group.shape,['noSelect','noUngrp','noMove',...(turn?['noRot']:[])]);
  const flipX=boolean(attr(transform,'flipH')) ? -1 : 1;
  const flipY=boolean(attr(transform,'flipV')) ? -1 : 1;
  const radians=turn*Math.PI/10800000;
  const cosine=Math.cos(radians), sine=Math.sin(radians);
  const baseLayer=Math.max(0,group.z-parts.length+1);
  const layers=parts.map((part,index)=>{
    const child=cloneOoxmlNode(part as OoxmlXmlNode);
    const change=drawingTransform(child as Xml);
    if (!change) throw new Error('组内对象缺少几何尺寸');
    const [x,y]=point(change,'off','x','y');
    const [width,height]=point(change,'ext','cx','cy');
    if (![x,y,width,height].every(Number.isSafeInteger) || !(width>0 && height>0)) throw new Error('子图形缺少原生变换');
    const dx=((x+width/2-innerX)*scaleX-group.position.width/2)*flipX;
    const dy=((y+height/2-innerY)*scaleY-group.position.height/2)*flipY;
    const extW=width*scaleX, extH=height*scaleY;
    const position={ x:group.position.x+group.position.width/2+dx*cosine-dy*sine-extW/2,
      y:group.position.y+group.position.height/2+dx*sine+dy*cosine-extH/2,width:extW,height:extH };
    const childRotation=attr(change,'rot');
    const rotation=turn + flipX*flipY*(scalar(childRotation)||0);
    if (flipX===-1) set(change,'flipH',boolean(attr(change,'flipH')) ? undefined : '1');
    if (flipY===-1) set(change,'flipV',boolean(attr(change,'flipV')) ? undefined : '1');
    if (rotation || childRotation !== undefined) set(change,'rot',(rotation % 21600000 + 21600000) % 21600000);
    setBox(change,{...position,x:0,y:0});
    if ((child as OoxmlXmlElement).name.namespaceUri===wpg) (child as OoxmlXmlElement).name=ooxmlName((child as OoxmlXmlElement).name.prefix,'wgp',wpg);
    const identity=leafIdentity(child as Xml);
    // Word stores non-visual properties on the anchor for stand-alone shapes and groups.
    if (identity && ((child as OoxmlXmlElement).name.namespaceUri === wsh || (child as OoxmlXmlElement).name.namespaceUri === wpg)) {
      (child as OoxmlXmlElement).children.splice((child as OoxmlXmlElement).children.indexOf(identity as OoxmlXmlNode),1);
    }
    const id=allocateId(used,nativeId(attr(identity,'id')));
    const frame=identity && identity===pictureIdentity(child as Xml) ? releasePicture(identity) : identity;
    bindShapeNamespaces(child as Xml);
    return frameSource(group,child as Xml,position,id,attr(frame as Xml,'name') || 'Shape ' + id,baseLayer+index,frame as Xml);
  });
  const parent=findParent(context.root,group.drawing as OoxmlXmlNode);
  if (!parent) throw new Error('无法定位组合的原生锚点');
  parent.children.splice(parent.children.indexOf(group.drawing as OoxmlXmlNode),1,...layers);
}
