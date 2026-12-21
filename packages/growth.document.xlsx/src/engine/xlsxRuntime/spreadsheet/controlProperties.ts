import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { EXCEL_VML_NAMESPACE, getXlsxVmlShapeId } from './comments.js';
import { xlsxLegacyDrawingRoot, xlsxVmlVisibility } from './legacyDrawingValidation.js';
import { sheetRange, sheetColumn } from '@mokrew/document/sheet-layout';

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
export function visibleVmlControls(entries:ReadonlyMap<string,Uint8Array>,part:string|undefined) {
  const visible=new Map<string,string>();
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
    if(visibility===undefined||visibility.toLowerCase()==='visible')visible.set(id,kind.toLowerCase());
  }
  return visible;
}

type Marker={column:number;row:number;columnOffset:number;rowOffset:number};
type SourceMarker={column:number;row:number;columnOffsetEmu:number;rowOffsetEmu:number};
type Form={id:string;kind:string;objectType?:string;anchor?:{from:Marker;to:Marker}};
export function visibleControlChoice(owner:Element,props:Element,shape:Element,form:Form,source:{from?:SourceMarker;to?:SourceMarker},visible:ReadonlyMap<string,string>) {
  const branches=children(owner);
  if(branches.length>2||branches[0]?.name.localName!=='Choice'||children(branches[0]).length!==1)return false;
  if(branches[1]&&(branches[1].name.namespaceUri!==ns.markupCompatibility||branches[1].name.localName!=='Fallback'||children(branches[1]).length))return false;
  if(!Object.hasOwn(editableFormTypes,form.kind)||!form.anchor||!shape||shape.name.localName!=='sp'||attr(shape,'macro'))return false;
  const id='_x0000_s'+form.id;
  if(!form.objectType||visible.get(id)!==form.objectType.toLowerCase())return false;
  const extensions=children(first(props,ns.drawingml,'extLst'),ns.drawingml,'ext');
  if(!extensions.some(e=>attr(e,'uri')?.toUpperCase()==='{63B3BB69-23CF-44E3-9099-C40C66FF867C}'&&
    attr(first(e,ns.drawing2010,'compatExt'),'spid')===id))return false;
  const same=(a:Marker,b?:SourceMarker)=>b&&a.column===b.column&&a.row===b.row&&
    a.columnOffset===b.columnOffsetEmu&&a.rowOffset===b.rowOffsetEmu;
  return same(form.anchor.from,source.from)&&same(form.anchor.to,source.to);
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
