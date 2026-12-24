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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import type { OoxmlXmlElement, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { sheetAxes,sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements,findOoxmlElements,firstOoxmlElement,getOoxmlAttribute,visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { cellOffset } from './gridIndex.js';

import type {XlsxPackageSource} from './packageSource.js';
import type {BoundWorksheet, XlsxWorksheetDrawing} from '../spreadsheet/spreadsheetTypes.js';
type Workbook={
  source: XlsxPackageSource;
  worksheets: ReadonlyMap<string,BoundWorksheet>;
};
type Item={id:string;category:string;name:string;cell?:string;protected?:string;media?:string;mime?:string;rotation?:number;clearFallback?:boolean};
type Relation={source:string;id:string;type:string;mode:string;resolved?:string};
export function embeddedShapes(tree?:OoxmlXmlDocument){
  const shapes=new Map<number,OoxmlXmlElement[]>();
  if(tree)visitOoxmlElements(tree,element=>{
    if(!['oleObject','control'].includes(element.name.localName))return;
    const id=Number(getOoxmlAttribute(element,'','shapeId'));
    if(!shapes.has(id))shapes.set(id,[]);
    shapes.get(id)?.push(element);
  });
  return shapes;
}

// Both preview and edit must recognize the same unambiguous Package layout.
// Inspect only the XML nodes, content types and OPC edges, never the .bin data.
export function worksheetPackageAttachment(sheetPart:string,sheetTree:OoxmlXmlDocument,drawingTree:OoxmlXmlDocument|undefined,
  target:XlsxWorksheetDrawing,objects:OoxmlXmlElement[],relations:readonly Relation[],contentType:(path:string)=>string|undefined){
  const {numericId,attachmentPartPath:payload,resourcePartPath:image,drawingPartPath:part}=target;
  if(target.kind!=='attachment'||target.attachment?.unavailable||target.indirectObject||target.resourceDiagnostic||target.external||target.camera||
    objects.length!==1||!payload||!image||!part||!/(?:^|\/)embeddings\/[^/]+\.bin$/iu.test(payload)||
    !/(?:^|\/)media\/[^/]+$/iu.test(image)||contentType(payload)!=='application/vnd.openxmlformats-officedocument.oleObject'||
    !contentType(image)?.startsWith('image/')||relations.some(rel=>rel.source===payload||rel.source===image))return;
  const ns=OOXML_NAMESPACE.spreadsheetml,r=OOXML_NAMESPACE.relationshipAttributes;
  const root=firstOoxmlElement(sheetTree,ns,'worksheet');
  if(!root||childOoxmlElements(root,ns,'oleObjects').length!==1||childOoxmlElements(root,ns,'drawing').length!==1)return;
  const container=firstOoxmlElement(root,ns,'oleObjects'),object=itemAt(objects, 0);
  if(!container || !childOoxmlElements(container,ns,'oleObject').includes(object)||
    getOoxmlAttribute(object,'','progId')!=='Package'||getOoxmlAttribute(object,'','link')!==undefined||
    !['0','false',undefined].includes(getOoxmlAttribute(object,'','autoLoad')))return;
  const props=firstOoxmlElement(object,ns,'objectPr');
  if(!props||childOoxmlElements(object,undefined,undefined).length!==1)return;
  const id=getOoxmlAttribute(object,r,'id'),preview=getOoxmlAttribute(props,r,'id');
  const ref=getOoxmlAttribute(firstOoxmlElement(root,ns,'drawing'),r,'id');
  const local=(owner:string,key:string|undefined,type:string,path:string)=>{
    const edges=relations.filter(rel=>rel.source===owner&&rel.id===key);
    const rel=edges[0];
    return key&&edges.length===1&&rel?.mode==='Internal'&&rel.type===r+'/'+type&&rel.resolved===path;
  };
  // Legacy files may reference their preview twice. The optional objectPr
  // persistence reference may also identify the same payload as oleObject.
  if(!local(sheetPart,id,'oleObject',payload)||
    (preview!==undefined&&!local(sheetPart,preview,'image',image)&&!local(sheetPart,preview,'oleObject',payload))||
    !local(sheetPart,ref,'drawing',part)||!local(part,target.relationshipId,'image',image)||
    relations.filter(edge=>edge.mode==='Internal'&&edge.resolved===part).length!==1)return;
  const refs=(tree:OoxmlXmlElement)=>{
    const values:string[]=[];
    visitOoxmlElements({children:[tree]},el=>{
      for(const attr of el.attributes)if(attr.name.namespaceUri===r||attr.name.namespaceUri===OOXML_NAMESPACE.strictRelationshipAttributes)
        values.push(attr.value);
    });
    return values;
  };
  if(refs(object).length!==(preview===undefined?1:2)||refs(root).filter(value=>value===ref).length!==1)return;
  // A reopened workbook may retain only the semantic drawing model. The edit
  // always supplies the native DrawingML tree, including indirect anchors.
  if(drawingTree){
    const xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const drawing=firstOoxmlElement(drawingTree,xdr,'wsDr');
    if(!drawing)return;
    const ids=findOoxmlElements(drawing,xdr,'cNvPr').filter(el=>Number(getOoxmlAttribute(el,'','id'))===numericId);
    if(ids.length!==1)return;
    const anchor=childOoxmlElements(drawing,xdr,undefined).find(el=>findOoxmlElements(el,xdr,'cNvPr').includes(itemAt(ids, 0)));
    if(!anchor||!['oneCellAnchor','twoCellAnchor','absoluteAnchor'].includes(anchor.name.localName)||
      findOoxmlElements(anchor,xdr,'cNvPr').length!==1||!firstOoxmlElement(anchor,xdr,'pic'))return;
    if(refs(anchor).length!==1)return;
  }
  return {root,container,object,id,preview};
}

// Only the worksheet and its DrawingML anchors are inspected. Never load or
// execute an embedded object, and never delete its preview as a normal image.
export function removableObjects(ast:Workbook,request:{sheetId:string;ranges:string[];floatingOnly?:boolean}){
  const sheet=ast.worksheets.get(request.sheetId);
  if(!sheet||sheet.opaqueSource||!isList(request.ranges)||!request.ranges.length)
    throw new Error('请选择工作表内的区域');
  const areas=request.ranges.map(ref=>{
    const area=sheetRange(ref);
    if(!area||area.sheet!==undefined)throw new Error('选择范围无效');
    return area;
  });
  const inside=(row:number,column:number)=>areas.some(({start,end})=>
    row>=start.row&&row<=end.row&&column>=start.column&&column<=end.column);
  const items:Item[]=[];
  const tree=ast.source.xmlParts.get(sheet.partPath)?.tree;
  const embedded=embeddedShapes(tree),pending=new Set(embedded.keys());
  let axes:ReturnType<typeof sheetAxes>|undefined;
  const absolute=(x:number,y:number)=>{
    axes??=sheetAxes({...sheet.layout,rows:sheet.rows.map(row=>omitUndefined({row:row.index,hidden:row.hidden,height:row.height})),columns:sheet.columnRanges});
    return {row:axes.rows.at(y),column:axes.columns.at(x)};
  };
  for(const drawing of sheet.drawings??[]){
    const {numericId,id,name,anchor,kind}=drawing;
    const objects=embedded.get(numericId)??[];
    pending.delete(numericId);
    const ole=objects.length>0||kind==='attachment'||kind==='control';
    const position=anchor.kind==='absolute'?absolute(anchor.x,anchor.y):anchor.from;
    if(!position||!inside(position.row,position.column))continue;
    const attachment=tree&&kind==='attachment'&&!request.floatingOnly&&
      sheet.drawings.filter(d=>d.numericId===numericId).length===1&&worksheetPackageAttachment(sheet.partPath,tree,
      ast.source.xmlParts.get(drawing.drawingPartPath)?.tree,drawing,objects,ast.source.relationships,
      path=>ast.source.parts.find(part=>part.path===path)?.contentType);
    const category=attachment?'attachment':ole?'ole':drawing.indirectObject?'other':kind==='image'?'picture':
      kind==='shape'?(drawing.textBox?'textbox':'shape'):'other';
    const reason=category==='ole'?'embedded':category==='other'?'unsupported':
      sheet.protection?.sheet&&sheet.protection?.objects?'locked':drawing.resourceDiagnostic||drawing.external?'unavailable':undefined;
    items.push({id,category,name,cell:sheetColumn(position.column)+position.row,
      ...(reason&&{protected:reason}),...(category==='picture'&&{rotation:drawing.rotation??0}),
      ...(drawing.resourcePartPath&&{media:drawing.resourcePartPath,mime:drawing.mimeType})});
  }
  for(const id of pending)items.push({id:'ole:'+id,category:'ole',name:'OLE',protected:'embedded'});
  if(request.floatingOnly)return items;
  const visited=new Set<string>();
  for(const {start,end} of areas){
    for(let index=cellOffset(sheet.cells,start);index<sheet.cells.length;index++){
      const cell=itemAt(sheet.cells, index);
      if(cell.row>end.row)break;
      if(cell.column<start.column||cell.column>end.column||visited.has(cell.reference))continue;
      const image=cell.metadata?.richValue?.localImage??cell.displayImage?.picture;
      if(!image)continue;
      visited.add(cell.reference);
      const reason=cell.formula&&(!cell.displayImage?.picture||cell.displayImage.derived)?'unsupported':sheet.protection?.sheet?'locked':undefined;
      items.push({id:cell.id,category:'cellImage',cell:cell.reference,name:image.alt||cell.reference,media:image.partPath,mime:image.contentType,
        ...(cell.displayImage?.picture&&{storage:'displayImage'}),clearFallback:cell.content?.kind==='error'&&cell.content.code==='#VALUE!',...(reason&&{protected:reason})});
    }
  }
  return items;
}

// Resolve the part from the current worksheet model. A request cannot name
// an arbitrary package part or access an attachment thumbnail.
export function worksheetPicture(ast:Workbook,request:{sheetId:string;drawingId:string}){
  const {sheetId,drawingId}=request;
  if(typeof drawingId!=='string')throw new TypeError('请选择图片');
  const cellPrefix=sheetId+':cell:';
  const cell=drawingId.startsWith(cellPrefix)?drawingId.slice(cellPrefix.length):undefined;
  const item=removableObjects(ast,{sheetId,ranges:[cell??'A1:XFD1048576'],floatingOnly:!cell})
    .find(object=>object.id===drawingId);
  if(!item||!['cellImage','picture'].includes(item.category)||item.protected||!item.media||
    !item.mime?.match(/^image\/(?:jpeg|png|gif|webp|bmp)$/iu))
    throw new Error('请选择可用的本地位图');
  return item;
}
