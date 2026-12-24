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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XmlElement } from './xmlMappedFields.js';
import { anchorNumber } from './worksheetDrawingSource.js';

export const contentDrawingNamespace='http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing';
const a14='http://schemas.microsoft.com/office/drawing/2010/main';
const modes=new Set(['clr','auto','gray','ltGray','invGray','grayWhite','blackGray','blackWhite','black','white','hidden']);
const lockNames=['noGrp','noSelect','noRot','noChangeAspect','noMove','noResize','noEditPoints',
  'noAdjustHandles','noChangeArrowheads','noChangeShapeType'];
const attr=(node:XmlElement,key:string)=>getOoxmlAttribute(node,'',key);
const children=(node:XmlElement)=>childOoxmlElements(node,undefined,undefined);
function invalid(field:string):never{throw new Error('Invalid xdr14:contentPart '+field)}
function flag(node:XmlElement,key:string,fallback=false){
  const raw=attr(node,key)?.trim();
  if(raw===undefined)return fallback;
  if(!['true','false','0','1'].includes(raw))invalid(key);
  return raw==='true'||raw==='1';
}
function integer(raw:string|undefined,min:number,max:number,name:string) {
  if(!raw||!/^[+-]?\d+$/u.test(raw.trim())||Number(raw)<min||Number(raw)>max)invalid(name);
  return Number(raw);
}
function sequence(node:XmlElement,uri:string,order:string[]){
  if(node.children.some(c=>(c.kind==='text'||c.kind==='cdata')&&c.value.trim()))invalid(node.name.localName+' text');
  const found:Record<string,XmlElement>={};
  let previous=-1;
  for(const child of children(node)){
    const {localName,namespaceUri}=child.name;
    const i=order.indexOf(localName);
    if(i<=previous||namespaceUri!==uri)invalid(node.name.localName+'/'+localName);
    previous=i;
    found[localName]=child;
    if(localName==='extLst')for(const ext of children(child)){
      if(ext.name.namespaceUri!==ns.drawingml||ext.name.localName!=='ext'||attr(ext,'uri')===undefined)invalid('extLst/ext');
    }
  }
  return found;
}
function transform(node:XmlElement) {
  const {off,ext}=sequence(node,ns.drawingml,['off','ext']);
  if(off)sequence(off,ns.drawingml,[]);
  if(ext)sequence(ext,ns.drawingml,[]);
  return {
    rotation:integer(attr(node,'rot')??'0',-2147483648,2147483647,'rot'),
    flipH:flag(node,'flipH'),flipV:flag(node,'flipV'),
    ...(off?{x:anchorNumber(attr(off,'x'),'offset','contentPart x'),y:anchorNumber(attr(off,'y'),'offset','contentPart y')}:{}),
    ...(ext?{cx:anchorNumber(attr(ext,'cx'),'extent','contentPart cx'),cy:anchorNumber(attr(ext,'cy'),'extent','contentPart cy')}:{}),
  };
}
function properties(node:XmlElement){
  const {cNvPr,cNvContentPartPr:ink}=sequence(node,contentDrawingNamespace,['cNvPr','cNvContentPartPr']);
  if(!cNvPr||attr(cNvPr,'name')===undefined)invalid('cNvPr name');
  sequence(cNvPr,ns.drawingml,['hlinkClick','hlinkHover','extLst']);
  const id=integer(attr(cNvPr,'id'),0,4294967295,'cNvPr id');
  const locks=ink&&sequence(ink,a14,['cpLocks','extLst']).cpLocks;
  if(locks)sequence(locks,a14,['extLst']);
  return {id,name:attr(cNvPr,'name'),hidden:flag(cNvPr,'hidden'),
    ...(ink?{isComment:flag(ink,'isComment',true),locks:lockNames.filter(name=>locks&&flag(locks,name))}:{})};
}

// MS-XLSX §2.6.148, .150–151. Read the retained drawing declaration even
// when an older renderer selects its fallback picture. Never return a macro.
export function drawingContentDetails(node:XmlElement) {
  const {nvContentPartPr,nvPr,xfrm,extLst}=sequence(node,contentDrawingNamespace,['nvContentPartPr','nvPr','xfrm','extLst']);
  const bwMode=attr(node,'bwMode')?.trim()??'auto';
  if(!modes.has(bwMode))invalid('bwMode');
  if(nvPr)sequence(nvPr,contentDrawingNamespace,[]);
  return {namespaceUri:contentDrawingNamespace,bwMode,
    ...(nvContentPartPr?{properties:properties(nvContentPartPr)}:{}),
    ...(nvPr?{published:flag(nvPr,'fPublished'),hasMacro:attr(nvPr,'macro')!==undefined}:{}),
    ...(xfrm?{transform:transform(xfrm)}:{}),extensionCount:extLst?children(extLst).length:0};
}
