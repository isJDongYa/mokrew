import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { EXCEL_VML_NAMESPACE, getXlsxVmlShapeId } from './comments.js';
import { xlsxLegacyDrawingRoot, xlsxVmlVisibility } from './legacyDrawingValidation.js';
import { type sheetAxes, sheetRange, sheetColumn } from '@mokrew/document/sheet-layout';

type Element = {kind:'element';name:{namespaceUri:string;localName:string};children:{kind:string;value?:string}[]};
const children=(node:Element|undefined,uri?:string,name?:string)=>node?childOoxmlElements(node,uri,name) as Element[]:[];
const first=(node:Element|undefined,uri:string,name:string)=>node&&firstOoxmlElement(node,uri,name) as Element|undefined;
const attr=(node:Element|undefined,name:string,uri='')=>getOoxmlAttribute(node,uri,name) as string|undefined;
export const propertyNamespace=ns.spreadsheet2010DataValidation;
export const propertyMime='application/vnd.ms-excel.controlproperties+xml';

// A passive form shape can be hidden behind an a14 Choice with an empty
// fallback. Accept only an anchor whose shape and compatibility ID agree.
export function controlChoice(root:Element,owner:Element,controls:ReadonlyMap<string,unknown>) {
  if(!controls.size||owner.name.namespaceUri!==ns.markupCompatibility||owner.name.localName!=='AlternateContent')return;
  const xdr=root.name.namespaceUri;
  for(const choice of children(owner,ns.markupCompatibility,'Choice')){
    const prefix=attr(choice,'Requires')?.trim();
    if(!prefix||/\s/u.test(prefix))continue;
    const required=[choice,owner,root].map(e=>attr(e,prefix,ns.xmlns)).find(v=>v!==undefined);
    if(required!==ns.drawing2010)continue;
    const anchors=children(choice,xdr);
    if(anchors.length!==1)return;
    const shape=first(anchors[0],xdr,'sp');
    const props=first(first(shape,xdr,'nvSpPr'),xdr,'cNvPr');
    const id=attr(props,'id');
    if(!id||!controls.has(id)||!props)return;
    const compat=findOoxmlElements(props,ns.drawing2010,'compatExt') as Element[];
    if(compat.length!==1||attr(compat[0],'spid')!=='_x0000_s'+id)return;
    return anchors[0];
  }
}

// A hidden DrawingML placeholder is not the visible form. Use only a
// uniquely matched VML control from the sheet's selected legacy drawing.
type VisibleHost={kind:string;shape:Element;client:Element};
export function visibleVmlControls(entries:ReadonlyMap<string,Uint8Array>,part:string|undefined) {
  const visible=new Map<string,VisibleHost>();
  if(!part)return visible;
  const seen=new Set<string>();
  const root=xlsxLegacyDrawingRoot(entries,part);
  for(const shape of children(root,ns.vml,'shape')) {
    const id=getXlsxVmlShapeId(shape);
    if(!id)continue;
    if(seen.has(id)){visible.delete(id);continue}
    seen.add(id);
    const clients=children(shape).filter(c=>c.name.localName==='ClientData');
    if(clients.length!==1)continue;
    const client=clients[0]!,uri=client.name.namespaceUri;
    if(uri!==EXCEL_VML_NAMESPACE&&uri!==ns.excel2006Main)continue;
    const kind=attr(client,'ObjectType');
    if(!kind||first(client,uri,'FmlaMacro'))continue;
    const flags=children(client,uri,'Visible');
    if(flags.length>1||flags[0]&&children(flags[0]).length)continue;
    const flag=flags[0]?.children.map(c=>c.value??'').join('').trim().toLowerCase();
    if(flag!==undefined&&!['','t','true','1'].includes(flag))continue;
    const visibility=xlsxVmlVisibility(attr(shape,'style'),flag);
    if(visibility===undefined||visibility.toLowerCase()==='visible')visible.set(id,{kind:kind.toLowerCase(),shape,client});
  }
  return visible;
}

// Some list hosts carry the top row and page length only on the
// legacy drawing. Keep the original properties distinct from these values.
export function listWindow(options:{page?:unknown;val?:unknown},client?:Element) {
  const legacy=(name:string)=>{
    if(!client||attr(client,'ObjectType')?.toLowerCase()!=='list')return;
    const nodes=children(client,client.name.namespaceUri,name);
    if(nodes.length!==1||children(nodes[0]).length)return;
    const raw=nodes[0]!.children.map(v=>v.value??'').join('').trim();
    if(/^\+?\d+$/u.test(raw)&&Number(raw)<=30000)return Number(raw);
  };
  const page=Number(options.page??legacy('Page'));
  const top=Number(options.val??legacy('Val')??0);
  return {page:Number.isInteger(page)&&page>0?page:undefined,scrollPosition:top};
}

type Marker={column:number;row:number;columnOffset:number;rowOffset:number};
type SourceMarker={column:number;row:number;columnOffsetEmu:number;rowOffsetEmu:number};
type Form={id:string;name?:string;kind:string;readOnly?:boolean;objectType?:string;anchor?:{from:Marker;to:Marker;moveWithCells:boolean;sizeWithCells:boolean}};
type Source={from?:SourceMarker;to?:SourceMarker;editAs:string};
type Grid=ReturnType<typeof sheetAxes>;
type Axis=Grid['rows'];

const same=(a:Marker,b:SourceMarker)=>a.column===b.column&&a.row===b.row&&
  a.columnOffset===b.columnOffsetEmu&&a.rowOffset===b.rowOffsetEmu;
const emu=(pixels:number)=>Math.round(pixels*9525);

// A full-cell offset and the following zero offset identify the same edge.
// Require both adjacent cells to have extent. Never skip a hidden dimension.
function sameEdge(axis:Axis,a:number,x:number,b:number,y:number):boolean {
  if(a===b)return x===y;
  if(a>b)return sameEdge(axis,b,y,a,x);
  return a+1===b && y===0 && x>0 && axis.size(b+1)>0 && x===emu(axis.size(a+1));
}

// The legacy drawing records cell offsets in points and an absolute box.
// A whole-twip form can have a fractional point in its sheet marker.
function hostPoints(host:VisibleHost,a:NonNullable<Form['anchor']>,twips:boolean) {
  const anchors=children(host.client,host.client.name.namespaceUri,'Anchor');
  if(anchors.length!==1 || children(anchors[0]).length)return;
  const raw=anchors[0]!.children.map(n=>n.value??'').join('').split(',').map(t=>t.trim());
  const point=(n:number)=>twips?Math.floor(n/12700):n/12700;
  const expected=[a.from,a.to].flatMap(p=>[p.column,point(p.columnOffset),p.row,point(p.rowOffset)]);
  if(raw.length!==8 || !raw.every((v,i)=>/^\d+$/u.test(v)&&Number(v)===expected[i]))return;
  const style=new Map<string,string>();
  for(const property of (attr(host.shape,'style')??'').split(';')) {
    if(!property.trim())continue;
    const [name,value,extra]=property.trim().toLowerCase().split(':');
    if(!name||!value||extra!==undefined||style.has(name.trim()))return;
    style.set(name.trim(),value.trim());
  }
  if(style.get('position')!=='absolute' || ['rotation','transform','margin'].some(n=>style.has(n)))return;
  for(const key of ['top','left'])if(style.has(key)&&(!twips||style.get(key)!=='0pt'))return;
  const points=(key:string)=>{
    const m=/^(\d+(?:\.\d+)?)pt$/u.exec(style.get(key)??'');
    const pt=m?Number(m[1]):NaN,units=Math.round(pt*12700);
    if(twips&&(!Number.isSafeInteger(units)||units%635!==0||units/12700!==pt))return NaN;
    return units;
  };
  return points;
}

// A fixed-size object's host can retain a pre-resize offset beyond the end
// of a cell. The matching VML anchor must independently record both host
// markers in points, and its absolute box must end exactly on the drawing edge.
function fixedEdge(host:VisibleHost,a:NonNullable<Form['anchor']>,grid:Grid,vertical:boolean) {
  const points=hostPoints(host,a,false);
  if(!points)return false;
  const start=points(vertical?'margin-top':'margin-left'),extent=points(vertical?'height':'width');
  const axis=vertical?grid.rows:grid.columns;
  const origin=vertical?a.from.row:a.from.column,edge=vertical?a.to.row:a.to.column;
  return extent>0 && start===emu(axis.offset(origin+1))+(vertical?a.from.rowOffset:a.from.columnOffset)
    && start+extent===emu(axis.offset(edge+2));
}

// A vertical resize can change only the bottom offset. Require both
// absolute row positions on the source grid. Different default fonts can
// change the digit width, so also prove that both column origins share
// one exact scale after subtracting the unchanged horizontal offsets.
function verticalResize(a:NonNullable<Form['anchor']>,to:SourceMarker,grid:Grid,
  x:number,y:number,width:number,height:number) {
  const {from:p,to:q}=a;
  if(q.columnOffset!==to.columnOffsetEmu||!q.rowOffset||q.row<=p.row||q.column<=p.column)return false;
  const {columns,rows}=grid;
  if(rows.size(p.row+1)<=0||to.rowOffsetEmu>=emu(rows.size(q.row+1))||
      columns.size(p.column+1)<=0||columns.size(q.column+1)<=0)return false;
  if(y!==emu(rows.offset(p.row+1))+p.rowOffset||y+height!==emu(rows.offset(q.row+1))+q.rowOffset)return false;
  const first=columns.offset(p.column+1),last=columns.offset(q.column+1);
  const left=x-p.columnOffset,right=x+width-q.columnOffset;
  return first>0&&last>first&&left>0&&right>left&&[first,last,left,right].every(Number.isSafeInteger)&&
    BigInt(first)*BigInt(right)===BigInt(last)*BigInt(left);
}

// Some form layouts store whole twips while the drawing retains EMUs.
// Require a matching visible frame and either two independent truncations
// or exact support from both sheet axes for a vertical resize.
function twipHost(host:VisibleHost,shape:Element,a:NonNullable<Form['anchor']>,source:Source,geometry?:()=>Grid|undefined) {
  const {from,to}=source;
  if(!a.moveWithCells||!a.sizeWithCells||source.editAs!=='twoCell'||!from||!to)return false;
  const twip=(value:number)=>Math.floor(value/635)*635;
  const match=(p:Marker,q:SourceMarker)=>p.column===q.column&&p.row===q.row&&
    p.columnOffset===twip(q.columnOffsetEmu)&&p.rowOffset===twip(q.rowOffsetEmu);
  if(!match(a.from,from)||!match(a.to,to)||same(a.to,to))return false;
  const points=hostPoints(host,a,true);
  if(!points)return false;
  const body=children(shape,shape.name.namespaceUri,'spPr');
  const transforms=children(body[0],ns.drawingml,'xfrm');
  const xfrm=transforms[0];
  if(body.length!==1||transforms.length!==1||!xfrm||['rot','flipH','flipV'].some(k=>attr(xfrm,k)!==undefined))return false;
  const [off,extent]=children(xfrm);
  if(children(xfrm).length!==2||off?.name.namespaceUri!==ns.drawingml||off.name.localName!=='off'||
    extent?.name.namespaceUri!==ns.drawingml||extent.name.localName!=='ext')return false;
  const x=points('margin-left'),y=points('margin-top'),width=points('width'),height=points('height');
  if(!(x>=0&&y>=0&&width>0&&height>0)||attr(off,'x')!==String(x)||attr(off,'y')!==String(y)||
    attr(extent,'cx')!==String(width)||attr(extent,'cy')!==String(height))return false;
  if(!same(a.from,from))return true;
  const grid=geometry?.();
  return !!grid&&verticalResize(a,to,grid,x,y,width,height);
}

function matchingAnchors(host:VisibleHost,a:NonNullable<Form['anchor']>,source:Source,geometry?:()=>Grid|undefined) {
  const {from,to}=source;
  if(!from||!to)return false;
  if(same(a.from,from)&&same(a.to,to))return true;
  const grid=geometry?.();
  if(!grid)return false;
  const row=(p:Marker,q:SourceMarker)=>sameEdge(grid.rows,p.row,p.rowOffset,q.row,q.rowOffsetEmu);
  const col=(p:Marker,q:SourceMarker)=>sameEdge(grid.columns,p.column,p.columnOffset,q.column,q.columnOffsetEmu);
  if(!row(a.from,from)||!col(a.from,from))return false;
  if(row(a.to,to)&&col(a.to,to))return true;
  if(source.editAs!=='oneCell'||!a.moveWithCells||a.sizeWithCells||!same(a.from,from))return false;
  const overflow=(axis:Axis,index:number,offset:number,next:number,end:number)=>
    index+1===next && end===0 && axis.size(next+1)>0 && axis.size(index+1)>0 && offset>emu(axis.size(index+1));
  if(a.to.column===to.column&&a.to.columnOffset===to.columnOffsetEmu &&
      overflow(grid.rows,a.to.row,a.to.rowOffset,to.row,to.rowOffsetEmu))return fixedEdge(host,a,grid,true);
  if(a.to.row===to.row&&a.to.rowOffset===to.rowOffsetEmu &&
      overflow(grid.columns,a.to.column,a.to.columnOffset,to.column,to.columnOffsetEmu))return fixedEdge(host,a,grid,false);
  return false;
}

function soleControlChoice(owner:Element) {
  if(owner.name.namespaceUri!==ns.markupCompatibility || owner.name.localName!=='AlternateContent')return;
  const [choice,fallback,...others]=children(owner);
  if(!choice || choice.name.namespaceUri!==ns.markupCompatibility || choice.name.localName!=='Choice' ||
    children(choice).length!==1 || others.length)return;
  if(fallback && (fallback.name.namespaceUri!==ns.markupCompatibility || fallback.name.localName!=='Fallback' ||
    fallback.children.some(c=>c.kind!=='text'||c.value?.trim())))return;
  return choice;
}

// Delete the enclosing choice only when it owns exactly this projected
// node. A second payload, alternate or fallback is never collateral.
export function controlRemovalOwner(parent:Element,target:Element) {
  if(parent.children.includes(target))return target;
  const wrapper=children(parent,ns.markupCompatibility,'AlternateContent')
    .find(owner=>soleControlChoice(owner)?.children.includes(target));
  if(!wrapper)throw Error('控件有其他兼容内容，不能安全删除。');
  return wrapper;
}

export function visibleControlChoice(owner:Element,props:Element,shape:Element,form:Form,source:Source,visible:ReadonlyMap<string,VisibleHost>,geometry?:()=>Grid|undefined) {
  if(!soleControlChoice(owner))return false;
  if(!Object.hasOwn(editableFormTypes,form.kind)||!form.anchor||!shape||shape.name.localName!=='sp'||attr(shape,'macro'))return false;
  const id='_x0000_s'+form.id;
  const host=visible.get(id);
  if(!host||!form.objectType||host.kind!==form.objectType.toLowerCase())return false;
  const extensions=children(first(props,ns.drawingml,'extLst'),ns.drawingml,'ext');
  if(!extensions.some(e=>attr(e,'uri')?.toUpperCase()==='{63B3BB69-23CF-44E3-9099-C40C66FF867C}'&&
    attr(first(e,ns.drawing2010,'compatExt'),'spid')===id))return false;
  if(matchingAnchors(host,form.anchor,source,geometry))return true;
  return !form.readOnly&&!!form.name&&form.name===attr(props,'name')&&form.name===attr(host.shape,'id')&&
    twipHost(host,shape,form.anchor,source,geometry);
}

// MCE projects clones. Match edits back to the selected source node, leaving
// other branches intact. Never edit the projection or all matching IDs.
export function controlSources(root:Element){
  const uri=root.name.namespaceUri;
  const direct=first(root,uri,'controls');
  if(!direct&&!children(root,ns.markupCompatibility,'AlternateContent').length)return {group:undefined,records:[],wrapped:false};
  if(direct&&!children(direct,ns.markupCompatibility).length)return {group:direct,records:children(direct,uri,'control'),wrapped:false};
  const originals=new Map<Element,Element>();
  const projected=processMarkupCompatibility({kind:'document',children:[root]},SUPPORTED_XLSX_NAMESPACES,{
    onElement(source:Element,copy:Element){originals.set(copy,source)},
  });
  const group=first(childOoxmlElements(projected,uri,'worksheet')[0] as Element|undefined,uri,'controls');
  const records=children(group,uri,'control').flatMap(c=>originals.get(c)??[]);
  return {group:group&&originals.get(group),records,wrapped:true};
}


const booleanFields=['colored','firstButton','horiz','justLastX','lockText','noThreeD','noThreeD2','multiLine','verticalBar','passwordEdit'];
const enums:Record<string,readonly string[]>={
  checked:['Unchecked','Checked','Mixed'],dropStyle:['combo','comboedit','simple'],
  seltype:['single','multi','extended'],editVal:['text','integer','number','reference','formula'],
  textHAlign:['left','center','right','justify','distributed'],textVAlign:['top','center','bottom','justify','distributed'],
};
const bounded=['min','max','inc','page','dropLines'];
export const editableFormTypes={checkbox:'CheckBox',label:'Label',group:'GBox',button:'Button',radio:'Radio',list:'List',combo:'Drop',scroll:'Scroll',spin:'Spin'} as const;
const formKinds=new Map(Object.entries({...editableFormTypes,editBox:'EditBox',dialog:'Dialog'}).map(([kind,type])=>[type,kind] as [string,string]));

function invalid(field:string):never {throw new Error('Invalid XLSX formControlPr '+field)}
function number(raw:string|undefined,field:string,fallback?:number){
  if(raw===undefined)return fallback;
  if(!/^\+?\d+$/u.test(raw.trim())||Number(raw)>(bounded.includes(field)?30000:4294967295))invalid(field);
  return Number(raw);
}
function firstCell(value:string){
  const range=sheetRange(value);
  if(!range)return;
  const head=value.slice(0,value.lastIndexOf('!')+1);
  return head+'$'+sheetColumn(range.start.column)+'$'+range.start.row;
}

// MS-XLSX 2.6.63–65. Do not treat nested extension records as list
// entries. An explicit range takes precedence even if the list cache is stale.
export function controlSettings(root:Element,presentation?:Element) {
  if(root.name.namespaceUri!==propertyNamespace||root.name.localName!=='formControlPr')invalid('root');
  const objectType=attr(root,'objectType')?.trim(),kind=objectType?formKinds.get(objectType):'unspecified';
  if(!kind)invalid('objectType');
  const numeric=kind==='spin'||kind==='scroll',choice=kind==='list'||kind==='combo';
  const flag=kind==='checkbox'||kind==='radio';
  const state=attr(root,'checked')?.trim();
  const options:Record<string,string|number|boolean>={};
  for(const name of booleanFields){
    const value=attr(root,name)?.trim();
    if(value===undefined)continue;
    if(!['1','true','0','false'].includes(value))invalid(name);
    options[name]=value==='1'||value==='true';
  }
  for(const [name,allowed] of Object.entries(enums)){
    const value=attr(root,name)?.trim();
    if(value!==undefined){
      if(!allowed.includes(value))invalid(name);
      options[name]=value;
    }
  }
  for(const field of [...bounded,'val','sel','dx','widthMin']){
    const value=number(attr(root,field),field);
    if(value!==undefined)options[field]=value;
  }
  const min=Number(options.min??0),max=options.max===undefined?undefined:Number(options.max);
  const position=Number(options.val??0);
  if(numeric&&max!==undefined&&max<min)invalid('min/max');
  if(numeric&&options.val!==undefined&&(position<min||max!==undefined&&position>max))invalid('val');
  const lists=children(root,propertyNamespace,'itemLst');
  if(lists.length>1||lists.length&&!choice)invalid('itemLst');
  const sourceItems=children(lists[0],propertyNamespace,'item').map(node=>attr(node,'val')??invalid('item/@val'));
  const inputRange=attr(root,'fmlaRange')??attr(presentation,'listFillRange');
  const selection=kind==='list'?String(options.seltype??'single'):'single';
  const multi=selection!=='single';
  const sourceLink=attr(root,'fmlaLink')??attr(presentation,'linkedCell');
  const groupLink=attr(root,'fmlaGroup'),textSource=attr(root,'fmlaTxbx');
  const ranges=[['fmlaGroup',groupLink],['fmlaLink',sourceLink],['fmlaRange',inputRange],['fmlaTxbx',textSource]] as const;
  for(const [name,value] of ranges){
    if(value===undefined)continue;
    const range=sheetRange(value);
    if(!range)invalid(name);
    if((name==='fmlaGroup'||name==='fmlaLink')&&(range.start.row!==range.end.row||range.start.column!==range.end.column))invalid(name);
  }
  const source=inputRange?sheetRange(inputRange):undefined;
  const count=source?(source.end.row-source.start.row+1)*(source.end.column-source.start.column+1):sourceItems.length;
  const selected=Number(options.sel??0);
  const tokens=attr(root,'multiSel')?.trim();
  if(tokens!==undefined&&selection!=='multi')invalid('multiSel');
  const selectedIndices=tokens?tokens.split(',').map(token=>number(token,'multiSel')!):[];
  if(selectedIndices.some(i=>i<1||i>count)||new Set(selectedIndices).size!==selectedIndices.length)invalid('multiSel');
  if(choice&&selected>count)invalid('sel');
  const linkedCell=(numeric||choice||flag)&&!multi?sourceLink:undefined;
  const readOnly=multi||['editBox','dialog','unspecified'].includes(kind)||!!attr(presentation,'macro')||!!attr(root,'fmlaMacro');
  return {kind,objectType,options,checked:flag&&state==='Checked',mixed:flag&&state==='Mixed',linkedCell,
    ...(readOnly&&{readOnly:true}),
    ...(sourceLink&&multi&&{ignoredLinkedCell:sourceLink}),
    ...(kind==='radio'&&{firstButton:options.firstButton===true}),
    ...(kind==='group'&&groupLink&&{groupLink}),
    ...((kind==='label'||kind==='editBox')&&textSource&&{textSource,textCell:firstCell(textSource)}),
    ...(numeric&&{min,max,step:Number(options.inc??1),value:position,page:options.page,
      ...(kind==='scroll'&&{horizontal:options.horiz===true})}),
    ...(choice&&{items:inputRange?[]:sourceItems,inputRange,value:selected,selection,selectedIndices,
      scrollPosition:position,...(kind==='combo'&&{dropLines:Number(options.dropLines??8)})})};
}
