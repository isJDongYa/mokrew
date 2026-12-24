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
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {ooxmlContentTypeForPart,type parseOoxmlPackageModel} from '@mokrew/document/opc/ooxml/packageModel';
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import {drawingObjectProperties,readWorksheetShapeTree,worksheetDrawingObject} from './worksheetDrawingSource.js';

type Element=Parameters<typeof worksheetDrawingObject>[0];
type Context={documentRelationshipNamespace:string;relationshipAttributeNamespace:string};
type Model=ReturnType<typeof parseOoxmlPackageModel>;
const drawingType='application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml';
const child=(e:Element|undefined,name:string)=>e&&firstOoxmlElement(e,e.name.namespaceUri,name) as Element|undefined;
const attr=(e:Element|undefined,name:string)=>getOoxmlAttribute(e,'',name) as string|undefined;

function marker(owner:Element,key:string){
  const marker=child(owner,key);
  function coordinate(name:string){
    const raw=child(marker,name)?.children.map(n=>n.kind==='text'||n.kind==='cdata'?n.value:'').join('').trim();
    const v=raw?Number(raw):NaN;
    if(!Number.isFinite(v)||v<0||v>1)throw new Error('Invalid chart drawing marker: '+key+'.'+name);
    return v;
  }
  return {x:coordinate('x'),y:coordinate('y')};
}

function extent(anchor:Element){
  const ext=child(anchor,'ext');
  function measure(name:string){
    const value=Number(attr(ext,name));
    if(!Number.isSafeInteger(value)||value<0||value>27273042316900)throw new Error('Invalid chart drawing extent: '+name);
    return value;
  }
  return {cx:measure('cx'),cy:measure('cy')};
}

// c:userShapes in chartSpace points to a separate c:userShapes root.
// Resolve its relationship on the chart part, never on the sheet drawing.
export function readChartShapes(entries:import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries,model:Model,context:Context,chartPart:string){
  function root(path:string){
    const e=inspectXlsxPartTree(entries,path).children.find((n:{kind:string})=>n.kind==='element') as Element|undefined;
    if(!e)throw new Error('Missing XLSX chart root: '+path);
    return e;
  }
  const chart=root(chartPart);
  if(chart.name.namespaceUri==='http://schemas.microsoft.com/office/drawing/2014/chartex')return;
  const strict=context.relationshipAttributeNamespace===ns.strictRelationshipAttributes;
  const chartNS=strict?ns.strictChart:ns.chart,shapeNS=strict?ns.strictChartDrawing:ns.chartDrawing;
  if(chart.name.localName!=='chartSpace'||chart.name.namespaceUri!==chartNS)
    throw new Error('Invalid XLSX chartSpace: '+chartPart);
  const refs=childOoxmlElements(chart,chartNS,'userShapes');
  if(!refs.length)return;
  const relationshipId=getOoxmlAttribute(refs[0],context.relationshipAttributeNamespace,'id');
  const links=model.relationshipSets.find((set:{sourcePart:string})=>set.sourcePart===chartPart)?.relationships;
  const link=links?.find((rel:{id:string})=>rel.id===relationshipId);
  if(refs.length!==1 || !link || link.targetMode!=='Internal' || link.type!==context.documentRelationshipNamespace+'/chartUserShapes' ||
    !link.resolvedTarget || ooxmlContentTypeForPart(model.contentTypes,link.resolvedTarget)?.toLowerCase()!==drawingType)
    throw new Error('Invalid XLSX chartUserShapes relationship: '+chartPart);
  const part=link.resolvedTarget,shapes=root(part);
  if(shapes.name.namespaceUri!==chartNS||shapes.name.localName!=='userShapes')throw new Error('Invalid XLSX userShapes root: '+part);
  const ids=new Set<number>();
  const items=(childOoxmlElements(shapes,shapeNS,undefined) as Element[]).map(anchor=>{
    const kind=anchor.name.localName,object=worksheetDrawingObject(anchor);
    if(!object||!['relSizeAnchor','absSizeAnchor'].includes(kind))throw new Error('Invalid XLSX chart drawing anchor: '+part);
    const properties=drawingObjectProperties(object);
    const id=Number(attr(properties,'id'));
    if(!Number.isInteger(id)||id<0||id>0xffffffff||ids.has(id))throw new Error('Invalid XLSX chart drawing identifier: '+part);
    ids.add(id);
    const from=marker(anchor,'from');
    return {kind,id,name:attr(properties,'name'),from,...(kind==='relSizeAnchor'?{to:marker(anchor,'to')}:{ext:extent(anchor)}),
      tree:readWorksheetShapeTree(object)};
  });
  return {relationshipId,part,items};
}
