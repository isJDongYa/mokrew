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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingExtension, DrawingNode as Node } from './drawingExtensions.js';
import { freezePptxTextMarkup } from './textBody.js';

type Summary=DrawingExtension['summary'];
type Site={owner:Node; remove:Node; replacement?:Node; summary:Summary};
const cdr14='http://schemas.microsoft.com/office/drawing/2010/chartDrawing';
const actionNs='http://schemas.microsoft.com/office/powerpoint/2014/inkAction';
const groupNs='http://www.w3.org/2003/InkML';
const contextNs='http://schemas.microsoft.com/ink/2010/main';
const emma='http://www.w3.org/2003/04/emma';
const mc=ns.markupCompatibility;
const children=(item?:Node,namespace?:string,name?:string):Node[]=>item ? childOoxmlElements(item,namespace,name) : [];
const only=(items:Node[])=>items.length===1?items[0]:undefined;
const one=(owner:Node|undefined,namespace:string,name:string)=>only(children(owner,namespace,name));
const attr=(node:Node|undefined,name:string,namespace=''):string|undefined=>node && getOoxmlAttribute(node,namespace,name);
const attrs=(node:Node,names:string[])=>Object.fromEntries(names.flatMap(name=>{
  const value=attr(node,name);
  return value===undefined ? [] : [[name,value]];
}));
const relationship=(node:Node)=>attr(node,'id',ns.relationshipAttributes)??attr(node,'id',ns.strictRelationshipAttributes);
const summarize=(node:Node,host:Summary['host'],attributes:Record<string,string>,uri=node.name.namespaceUri):Summary=>
  Object.freeze({kind:node.name.localName,host,attributes:Object.freeze(attributes),uri,removable:true,
    children:Object.freeze(children(node).slice(0,24).map(el=>el.name.localName))});

function alternate(wrapper:Node,namespace:string,backup:string) {
  const choice=one(wrapper,mc,'Choice'),failure=one(wrapper,mc,'Fallback');
  const replacement=one(failure,namespace,backup);
  if (!choice||!failure||!replacement||children(wrapper).length!==2||children(choice).length!==1||children(failure).length!==1) return;
  const selected=itemAt(children(choice), 0);
  const required=(attr(choice,'Requires')??'').trim().split(/\s+/u);
  if (!required.length||!required[0]) return;
  return {selected,replacement,required};
}

export function drawingPartSites(root:Node,chart=false) {
  const result:Site[]=[];
  const a=[ns.strictDrawingml,ns.strictChart].some(uri=>uri===root.name.namespaceUri)?ns.strictDrawingml:ns.drawingml;
  const namespace=chart ? root.name.namespaceUri+'Drawing' : a;
  const drawing=chart ? cdr14 : ns.drawing2010;
  const read=(owner:Node,remove:Node,part:Node,replacement?:Node)=>{
    const id=relationship(part);
    if(!id)return;
    const identity=one(one(part,drawing,'nvContentPartPr'),drawing,'cNvPr'),transform=one(part,drawing,'xfrm');
    const offset=one(transform,a,'off'),dimensions=one(transform,a,'ext');
    const summary=summarize(part,chart?'chartDrawing':'gvml',{relationshipId:id,...(chart?{bwMode:'auto'}:{}),
      ...attrs(part,['bwMode']),...(identity?attrs(identity,['id','name']):{}),
      ...(offset?attrs(offset,['x','y']):{}),...(dimensions?attrs(dimensions,['cx','cy']):{})});
    result.push({owner,remove,summary,...optionalField('replacement', replacement)});
  };
  function group(owner:Node,depth:number) {
    if (depth>64) return;
    if (!chart) {
      const list=one(owner,a,'extLst');
      for (const item of children(list,a,'ext')) {
        const marker=one(item,drawing,'isCanvas'),uri=attr(item,'uri');
        if (!list||!marker||children(item).length!==1||uri?.toUpperCase()!=='{42C33886-CC25-47F2-ACA8-312CCD89CECE}'
          ||!['true','false','1','0'].includes(attr(marker,'val')??'')) continue;
        result.push({owner:list,remove:item,summary:summarize(marker,'gvml',attrs(marker,['val']),uri)});
      }
    }
    for (const child of children(owner,namespace,'grpSp')) group(child,depth+1);
    if (chart && owner.name.localName==='grpSp') for(const child of children(owner,cdr14,'contentPart'))read(owner,child,child);
    for(const wrapper of children(owner,mc,'AlternateContent')) {
      const branch=alternate(wrapper,namespace,'sp');
      if (branch && branch.required.length===1 && branch.selected.name.namespaceUri===drawing
        && branch.selected.name.localName==='contentPart') read(owner,wrapper,branch.selected,branch.replacement);
    }
  }
  if (chart && root.name.localName==='userShapes' && [ns.strictChart,ns.chart].some(uri=>uri===root.name.namespaceUri)) {
    for(const anchor of children(root,namespace)) if(['relSizeAnchor','absSizeAnchor'].includes(anchor.name.localName))group(anchor,0);
  } else if(!chart && root.name.localName==='graphicData' && attr(root,'uri')===a) {
    for(const shape of children(root,a,'grpSp'))group(shape,0);
  }
  return result;
}

export function inkContextSites(ink:Node) {
  const sites:Site[]=[];
  function scan(parent:Node,depth:number) {
    if (depth>64)return;
    for(const group of children(parent,groupNs,'traceGroup')) {
      for(const annotation of children(group,groupNs,'annotationXML')) {
        // Accept both §2.11's direct interpretation and §2.1.4's emma wrapper.
        const container=one(annotation,emma,'emma')??annotation;
        const interpretation=one(container,emma,'interpretation');
        const marker=one(interpretation,contextNs,'context');
        if (!marker || !attr(marker,'type') || attr(interpretation,'mode',emma)!=='ink')continue;
        const summary=summarize(marker,'traceGroup',attrs(marker,['type','id','alignmentLevel','contentType','rotationAngle','semanticType','shapeName']));
        // Removing the last interpretation would leave an invalid EMMA root.
        // Do not discard an independent annotation, alternative or classifier.
        const unique=children(annotation).length===1 && children(container).length===1 && children(interpretation).length===1;
        sites.push({owner:group,remove:annotation,summary:unique?summary:Object.freeze({...summary,removable:false})});
      }
      scan(group,depth+1);
    }
  }
  if(ink.name.namespaceUri===groupNs&&ink.name.localName==='ink')scan(ink,0);
  return sites;
}

export function inkActionSites(tree:Node) {
  const sites=new Map<string,Site[]>();
  const p=tree.name?.namespaceUri;
  if(p!==ns.presentationml&&p!==ns.strictPresentationml)return sites;
  function scan(owner:Node,depth:number) {
    if(depth>64)return;
    for(const group of children(owner,p,'grpSp'))scan(group,depth+1);
    for(const wrapper of children(owner,mc,'AlternateContent')){
      const branch=alternate(wrapper,p,'pic');
      if(!branch||branch.required.length!==2||branch.selected.name.namespaceUri!==p||branch.selected.name.localName!=='contentPart')continue;
      const identity=one(one(branch.replacement,p,'nvPicPr'),p,'cNvPr');
      const id=attr(identity,'id'),rid=relationship(branch.selected);
      if(!id||!rid)continue;
      const summary={...summarize(branch.selected,'inkAlternative',{relationshipId:rid},actionNs),kind:'actions'};
      const prior=sites.get(id)??[];
      prior.push({owner,remove:wrapper,replacement:branch.replacement,summary});
      sites.set(id,prior);
    }
  }
  scan(tree,0);
  return sites;
}

export function actionSummary(site:Site,root:Node) {
  if(root.name.localName!=='actions'||root.name.namespaceUri!==actionNs||!attr(root,'lengthUnit')||!attr(root,'timeUnit'))return;
  const direct=children(root,actionNs,'action');
  return Object.freeze({summary:summarize(root,site.summary.host,{...site.summary.attributes,...attrs(root,['lengthUnit','timeUnit']),
    ...(direct.length===1?attrs(itemAt(direct, 0),['type','startTime']):{})})});
}

export function drawingParts<T extends DrawingExtension>(sites:Site[],prior:readonly T[]|undefined,partPath?:string,syntax?:Node) {
  if(!sites.length)return prior;
  const exposed=syntax && freezePptxTextMarkup(syntax);
  return Object.freeze([...(prior??[]),...sites.map(({summary}):DrawingExtension & {field?:never; value?:never}=>Object.freeze({summary,...optionalField('partPath', partPath),...optionalField('exposed', exposed)}))]);
}
