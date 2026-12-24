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
import {childOoxmlElements,findOoxmlElements,firstOoxmlElement,getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {ooxmlContentTypeForPart,type parseOoxmlPackageModel} from '@mokrew/document/opc/ooxml/packageModel';
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import {xlsxImageIssue} from './mediaResources.js';
import {parseWordDiagramContent} from './chartContent.js';
import type {worksheetDrawingObject} from './worksheetDrawingSource.js';

export type Element=Parameters<typeof worksheetDrawingObject>[0];
export type Link={id:string;type:string;targetMode:string;resolvedTarget:string};
export type Source={entries:import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries;model:ReturnType<typeof parseOoxmlPackageModel>;
  pkg:Parameters<typeof parseWordDiagramContent>[0];owner:string;relationships:string;relAttr:string;art:string;diagram:string};
const vendor='http://schemas.microsoft.com/office/drawing/2008/diagram';
const drawingRel='http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const diagramType='application/vnd.openxmlformats-officedocument.drawingml.diagram';
const roles=[
  ['data','dm','diagramData','Data','dataModel'],
  ['layout','lo','diagramLayout','Layout','layoutDef'],
  ['quickStyle','qs','diagramQuickStyle','Style','styleDef'],
  ['colors','cs','diagramColors','Colors','colorsDef'],
] as const;
const child=(e:Element|undefined,uri:string,key:string)=>e&&firstOoxmlElement(e,uri,key);
const children=(e:Element|undefined,uri:string,key:string)=>e?childOoxmlElements(e,uri,key):[];
const attr=(e:Element|undefined,key:string)=>getOoxmlAttribute(e,'',key);
const links=(s:Source,part:string):readonly Link[]=>s.model.relationshipSets.find((set:{sourcePart:string})=>set.sourcePart===part)?.relationships??[];

// The explicit four r:* references live on the worksheet drawing, even if
// the producer uses nonstandard part names. Never infer a target by suffix.
export function resolveDrawingPart(s:Source,id:string|undefined,role:string,type:string,uri:string,root:string){
  const matches=id?links(s,s.owner).filter(rel=>rel.id===id):[];
  const rel=matches[0];
  if(matches.length!==1||rel?.type!==role||rel.targetMode!=='Internal')
    throw new Error('Invalid drawing relationship '+(id??'(missing)')+' for '+root);
  const part=rel.resolvedTarget;
  if(!s.entries.has(part)||ooxmlContentTypeForPart(s.model.contentTypes,part)?.toLowerCase()!==type.toLowerCase())
    throw new Error('Invalid drawing part or content type for '+root+' ('+id+')');
  const node=firstOoxmlElement(inspectXlsxPartTree(s.entries,part),uri,root);
  if(!node)throw new Error('Invalid drawing root or namespace for '+root+' ('+id+')');
  return {part,node,relationshipId:rel.id};
}

function key(raw?:string){
  const value=raw?.trim();
  if(value&&/^[+-]?\d+$/u.test(value)&&Number(value)>=-2147483648&&Number(value)<=2147483647)return String(Number(value));
  if(value&&/^\{[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}$/iu.test(value))return value.toUpperCase();
  throw new Error('Invalid diagram model identifier');
}
function indexed(items:Element[]){
  const byId=new Map<string,Element>();
  for(const item of items){
    const id=key(attr(item,'modelId'));
    if(byId.has(id))throw new Error('Duplicate diagram model identifier');
    byId.set(id,item);
  }
  return byId;
}
function validateModel(data:Element,dgm:string){
  const list=child(data,dgm,'ptLst');
  if(!list)throw new Error('Missing diagram point list');
  const points=children(list,dgm,'pt');
  const edges=children(child(data,dgm,'cxnLst'),dgm,'cxn');
  const byId=indexed(points),connections=indexed(edges);
  for(const edge of edges){
    for(const end of ['srcId','destId']){
      if(!byId.has(key(attr(edge,end))))throw new Error('Dangling diagram connection '+end);
    }
    for(const order of ['srcOrd','destOrd']){
      const raw=attr(edge,order);
      if(!raw||!/^\+?\d+$/u.test(raw)||Number(raw)>4294967295)throw new Error('Invalid diagram '+order);
    }
    for(const type of ['parTrans','sibTrans']){
      const ref=attr(edge,type+'Id');
      if(ref!==undefined&&ref!=='0'&&attr(byId.get(key(ref)), 'type')!==type)throw new Error('Invalid diagram '+type+'Id');
    }
  }
  for(const point of points){
    const ref=attr(point,'cxnId');
    if(ref!==undefined&&ref!=='0'&&!connections.has(key(ref)))throw new Error('Dangling diagram transition');
  }
  return {points,edges,byId};
}

function assets(s:Source,role:string,path:string,node:Element){
  const owned=links(s,path);
  const image=s.relationships+'/image',hyperlink=s.relationships+'/hyperlink';
  for(const link of owned){
    if(!link.type.startsWith(s.relationships+'/'))continue;
    if((role==='data'||role==='layout'||role==='drawing')&&link.type===image)continue;
    if((role==='data'||role==='drawing')&&link.type===hyperlink)continue;
    throw new Error('Invalid diagram dependency on '+role);
  }
  const results: { owner: string; kind: string; relationshipId: string; mode: string; part?: string; contentType?: string; }[]=[];
  for(const name of ['blip','hlinkClick','hlinkHover']){
    for(const item of findOoxmlElements(node,s.art,name)){
      for(const field of name==='blip'?['embed','link']:['id']){
        const id=getOoxmlAttribute(item,s.relAttr,field);
        if(!id)continue;
        const link=owned.find(rel=>rel.id===id);
        if(!link||link.type!==(name==='blip'?image:hyperlink)||field==='embed'&&link.targetMode!=='Internal')
          throw new Error('Invalid diagram resource relationship '+id);
        const binding={owner:role,kind:name==='blip'?'image':'hyperlink',relationshipId:id,mode:link.targetMode};
        if(link.targetMode==='External'){results.push(binding);continue}
        const part=link.resolvedTarget;
        const contentType=ooxmlContentTypeForPart(s.model.contentTypes,part);
        if(!s.entries.get(part)?.length||!contentType||name==='blip'&&xlsxImageIssue(s.entries.get(part),contentType))
          throw new Error('Missing or incompatible diagram resource '+id);
        results.push({...binding,part,contentType});
      }
    }
  }
  return results;
}

export function readDiagram(s:Source,data:Element){
  const refs=children(data,s.diagram,'relIds');
  if(attr(data,'uri')!==s.diagram||refs.length!==1)throw new Error('Invalid diagram graphicData or relIds');
  const parts:Record<string,string>={},relationships:Record<string,string>={};
  const resources: { owner: string; kind: string; relationshipId: string; mode: string; part?: string; contentType?: string; }[]=[];
  let model:Element|undefined;
  for(const [role,field,kind,type,root] of roles){
    const id=getOoxmlAttribute(refs[0],s.relAttr,field);
    const link=resolveDrawingPart(s,id,s.relationships+'/'+kind,diagramType+type+'+xml',s.diagram,root);
    parts[role]=link.part;
    relationships[role]=link.relationshipId;
    resources.push(...assets(s,role,link.part,link.node));
    if(role==='data')model=link.node;
  }
  if (!model) throw new Error('Missing XLSX diagram part');
  const {points,edges,byId}=validateModel(model,s.diagram);
  // MS-ODRAWXML 2.1.3 and 2.10. dataModelExt/@relId resolves against
  // the host drawing, not the data XML's own image relationships.
  const extension=children(child(model,s.diagram,'extLst'),s.art,'ext')
    .filter(ext=>attr(ext,'uri')===vendor).flatMap(ext=>children(ext,vendor,'dataModelExt'));
  const shapes: ({ modelId: string | undefined; geometry: string | undefined; })[]=[];
  if(extension.length){
    if(extension.length!==1)throw new Error('Ambiguous diagram layout hint');
    const id=attr(extension[0],'relId');
    const visual=resolveDrawingPart(s,id,drawingRel,'application/vnd.ms-office.drawingml.diagramDrawing+xml',vendor,'drawing');
    const tree=child(visual.node,vendor,'spTree');
    if(!tree)throw new Error('Missing diagram drawing shape tree');
    for(const shape of findOoxmlElements(tree,vendor,'sp')){
      const modelId=attr(shape,'modelId');
      if(modelId!==undefined&&!byId.has(key(modelId)))throw new Error('Unknown diagram shape modelId');
      shapes.push({modelId,geometry:getOoxmlAttribute(child(child(shape,vendor,'spPr'),s.art,'prstGeom'),'','prst')});
    }
    parts.drawing=visual.part;
    relationships.drawing=visual.relationshipId;
    resources.push(...assets(s,'drawing',visual.part,visual.node));
  }
  const diagram=parseWordDiagramContent(s.pkg,{...parts,points,edges});
  if(!diagram)throw new Error('Missing diagram dataModel');
  return {...diagram,relationships,resources,shapes};
}
