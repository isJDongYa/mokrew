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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { slicerDrawingNamespace, timelineDrawingNamespace } from './pivotLinkedParts.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

const supported = new Set([...SUPPORTED_XLSX_NAMESPACES, slicerDrawingNamespace, timelineDrawingNamespace,
  'http://schemas.microsoft.com/office/drawing/2010/main',
  'http://schemas.microsoft.com/office/drawing/2012/slicer',
  // MS-XLSX §2.2.4.2 spells the Choice capability differently from the
  // element namespace in §5.2. Never use that spelling to match the element.
  'http://schemas.microsoft.com/office/drawingml/2010/slicer',
]);
const anchors = new Set(['oneCellAnchor','twoCellAnchor','absoluteAnchor']);
const children=(element:Element)=>childOoxmlElements(element,undefined,undefined);
const named=(node:Element|undefined,uri:string,name:string)=>node?.name.namespaceUri===uri && node.name.localName===name;
const kind=(node:Element)=>named(node,slicerDrawingNamespace,'slicer')?'slicer':
  named(node,timelineDrawingNamespace,'timeslicer')?'timeline':undefined;
type Drawing = {anchor:Element; element:Element; kind:'slicer'|'timeline'};

// A plain descendant search would count inactive MCE alternatives and
// accidentally bind controls hidden in unrelated clientData/extension nodes.
export function pivotControlDrawings(root:Element,path?:string):Drawing[] {
  const direct=new Set<Element>();
  let present=false;
  function scan(parent:Element) {
    for(const item of children(parent)){
      if(kind(item)){
        present=true;
        if(named(parent,ns.markupCompatibility,'Choice'))direct.add(item);
      } else scan(item);
    }
  }
  scan(root);
  if(!present)return [];
  const originals=new WeakMap<Element,Element>();
  const document=processMarkupCompatibility({kind:'document',children:[root]},supported,{
    ignorePreservation:true,validateOrder:!!path,
    onElement:(source:Element,copy:Element)=>originals.set(copy,source),
  });
  const xdr=root.name.namespaceUri;
  const a=xdr===ns.strictSpreadsheetDrawing?ns.strictDrawingml:ns.drawingml;
  const matches:Drawing[]=[];
  const stack:Element[]=[];
  function visit(node:Element) {
    const type=kind(node);
    if(!type) {
      stack.push(node);
      for(const child of children(node))visit(child);
      stack.pop();
      return;
    }
    const anchor=stack[1], source=originals.get(node);
    let i=2;
    while(named(stack[i],xdr,'grpSp'))i++;
    const validAnchor=anchor?.name.namespaceUri===xdr && anchors.has(anchor.name.localName);
    const frame=named(stack[i],xdr,'graphicFrame') && named(stack[i+1],a,'graphic') &&
      named(stack[i+2],a,'graphicData') && stack.length===i+3 &&
      getOoxmlAttribute(stack[i+2],'','uri')===node.name.namespaceUri;
    if(!source || !validAnchor || !(frame || (i===stack.length && direct.has(source)))) {
      if(path)throw new Error('XLSX '+type+' '+path+': invalid control drawing host');
      return;
    }
    if(path) {
      const extension=children(node);
      if(extension.length>1 || extension.some(el=>!named(el,node.name.namespaceUri,'extLst')) ||
         node.attributes.some(at=>!at.name.namespaceUri && at.name.localName!=='name') || !getOoxmlAttribute(node,'','name'))
        throw new Error('XLSX '+type+' '+path+': invalid control drawing content');
    }
    const original=anchor && originals.get(anchor);
    if(!source || !original)throw new Error('Missing XLSX pivot drawing source');
    matches.push({anchor:original,element:source,kind:type});
  }
  const projected=document.children.find(item=>item.kind==='element');
  if(projected)visit(projected);
  return matches;
}

// MS-XLSX §§2.6.11–14, 2.6.98–101 and SML CT_PivotCaches are closed
// sequences of references. Never silently filter an unexpected sibling.
export function pivotControlRefs(group:Element,key:string,uri:string,rel:string,
    path:string,family:'slicer'|'timeline'|'pivot') {
  const refs=children(group);
  const pivot=key==='pivotCache';
  const bad=refs.some(ref=>{
    const id=getOoxmlAttribute(ref,rel,'id');
    const cacheId=getOoxmlAttribute(ref,'','cacheId')?.trim();
    return !named(ref,uri,key) || !id || children(ref).length ||
      ref.attributes.some(a=>!a.name.namespaceUri && !(pivot && a.name.localName==='cacheId')) ||
      (pivot && (!cacheId || !/^\+?\d+$/.test(cacheId) || Number(cacheId)>0xffffffff));
  });
  if(!refs.length || bad || group.attributes.some(a=>!a.name.namespaceUri))
    throw new Error('XLSX '+family+' '+path+': invalid '+group.name.localName+' reference list');
  return refs;
}
