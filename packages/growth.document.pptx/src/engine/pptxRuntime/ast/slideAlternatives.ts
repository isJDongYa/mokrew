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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingNode as Node } from './drawingExtensions.js';

export const addInNamespace='http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
export const addInRelationship='http://schemas.microsoft.com/office/2011/relationships/webextension';
const powerpoint='http://schemas.microsoft.com/office/powerpoint/';
const rules=new Map<string,{ns:string;required:readonly string[];fallback:string}>([
  ['webextensionref',{ns:addInNamespace,required:[addInNamespace,powerpoint+'2013/contentapp'],fallback:'pic'}],
  ['contentPart',{ns:ns.presentationml,required:[ns.powerpoint2010,powerpoint+'2014/inkAction'],fallback:'pic'}],
  ...(['sld','section','summary'] as const).map(kind=>{
    const name=kind+'Zm',uri=powerpoint+'2016/'+(kind==='sld'?'slide':kind)+'zoom';
    return [name,{ns:uri,required:[uri],fallback:kind==='summary'?'grpSp':'pic'}] as const;
  }),
]);
const children=(item?:Node,namespace?:string,name?:string):Node[]=>item ? childOoxmlElements(item,namespace,name) : [];
const only=(items:Node[])=>items.length===1?items[0]:undefined;
const one=(owner:Node|undefined,namespace:string,name:string)=>only(children(owner,namespace,name));
const attr=(node:Node|undefined,name:string,namespace=''):string|undefined=>node && getOoxmlAttribute(node,namespace,name);

// The editor updates the native frame and the paired preview together.
export function pairedModelBranch(wrapper: Node) {
  const mc = ns.markupCompatibility;
  if (wrapper.name.namespaceUri !== mc || wrapper.name.localName !== 'AlternateContent' || children(wrapper).length !== 2) return;
  const choice = one(wrapper,mc,'Choice'), fallback = one(wrapper,mc,'Fallback');
  const frame = only(children(choice)), picture = only(children(fallback));
  if (!choice || !frame || !picture || frame.name.localName !== 'graphicFrame' || picture.name.localName !== 'pic'
    || frame.name.namespaceUri !== picture.name.namespaceUri) return;
  const p = picture.name.namespaceUri;
  if (p !== ns.presentationml && p !== ns.strictPresentationml) return;
  const a = p === ns.presentationml ? ns.drawingml : ns.strictDrawingml;
  const data = one(one(frame,a,'graphic'),a,'graphicData');
  const model = one(data,'http://schemas.microsoft.com/office/drawing/2017/model3d','model3d');
  if (model && attr(data,'uri') === model.name.namespaceUri) return { wrapper, choice, picture, frame, model };
  return undefined;
}

export function modelPerspectiveLens(model: Node) {
  const uri = model.name.namespaceUri;
  const camera = one(model, uri, 'camera');
  return camera && !children(camera, uri, 'orthographic').length ? one(camera, uri, 'perspective') : undefined;
}

// Require a single recognized choice and a single native preview. MCE has
// already resolved Requires against all in-scope declarations, including aliases.
export type ChoiceInfo={selected:number|'fallback'|null;choices:{requires:{namespace:string|undefined}[]}[]};
export function matchedAlternative(info:ChoiceInfo,wrapper:Node) {
  if(info.selected!=='fallback'||info.choices.length!==1||children(wrapper).length!==2)return;
  const selected=only(children(one(wrapper,ns.markupCompatibility,'Choice')));
  const picture=only(children(one(wrapper,ns.markupCompatibility,'Fallback')));
  if(!selected||!picture||![ns.presentationml,ns.strictPresentationml].some(uri=>uri===picture.name.namespaceUri))return;
  const rule=rules.get(selected.name.localName);
  const required=itemAt(info.choices, 0).requires.map(entry=>entry.namespace);
  if(!rule||rule.fallback!==picture.name.localName||rule.ns!==selected.name.namespaceUri
    ||rule.required.length!==required.length||!rule.required.every(uri=>required.includes(uri)))return;
  return {selected,picture};
}

export function readOfficeAddIn(root:Node) {
  if(root.name.namespaceUri!==addInNamespace||root.name.localName!=='webextension')return;
  const reference=one(root,addInNamespace,'reference');
  if(!reference||!attr(reference,'id')||!attr(root,'id'))return;
  const snapshot=one(root,addInNamespace,'snapshot');
  // The property values, store paths and add-in manifest remain private
  // authored data. Never turn any of these into an executable action.
  return Object.freeze({instanceId:attr(root,'id'),referenceId:attr(reference,'id'),
    version:attr(reference,'version'),storeType:attr(reference,'storeType'),
    propertyCount:children(one(root,addInNamespace,'properties'),addInNamespace,'property').length,
    bindingCount:children(one(root,addInNamespace,'bindings'),addInNamespace,'binding').length,
    snapshotRelationshipId:attr(snapshot,'embed',ns.relationshipAttributes)??attr(snapshot,'embed',ns.strictRelationshipAttributes)});
}

type ZoomKind='slide'|'section'|'summary';
type ZoomItem=Readonly<{
  id:string; sectionId?:string; slideId?:string; creationId?:number; title?:string; description?:string;
  returnToParent:boolean; showBackground:boolean; imageType:string; transitionDuration?:string; relationshipId?:string;
}>;
export type PptxZoom=Readonly<{kind:ZoomKind;items:readonly ZoomItem[];layout?:string;summaryItem?:boolean}>;
type Deck={slides:readonly {id?:string;partPath?:string;creationId?:number;hidden?:boolean}[];
  sections?:readonly {id:string;slideIds:readonly string[];name?:string}[]};

export function parsePptxZoom(selected:Node):PptxZoom|undefined {
  const {localName:name,namespaceUri:uri}=selected.name;
  const kind=name==='sectionZm'?'section':name==='summaryZm'?'summary':name==='sldZm'?'slide':undefined;
  if(!kind||rules.get(name)?.ns!==uri)return;
  const items=children(selected,uri,name+'Obj').flatMap(source=>{
    const properties=one(source,uri,'zmPr');
    const id=attr(properties,'id');
    if(!id)return [];
    const fill=one(properties,powerpoint+'2016/6/main','blipFill');
    const blip=one(fill,ns.drawingml,'blip')??one(fill,ns.strictDrawingml,'blip');
    const flag=(key:string)=>!['0','false'].includes(attr(properties,key)??'true');
    const creation=attr(source,'cId');
    return [Object.freeze(omitUndefined({id,slideId:attr(source,'sldId'),sectionId:attr(source,'sectionId'),
      ...(creation!==undefined?{creationId:Number(creation)}:{}),
      returnToParent:flag('returnToParent'),showBackground:flag('showBg'),imageType:attr(properties,'imageType')??'preview',
      transitionDuration:attr(properties,'transitionDur'),title:attr(source,'title'),description:attr(source,'descr'),
      relationshipId:attr(blip,'embed',ns.relationshipAttributes)??attr(blip,'embed',ns.strictRelationshipAttributes)}))];
  });
  const layout=children(selected,uri).find(node=>['gridLayout','fixedLayout'].includes(node.name.localName))?.name.localName;
  return Object.freeze({kind,items:Object.freeze(items),...(layout?{layout}:{})});
}

// Associate by image relationship, never by the current slide position.
// A reused image is paired by occurrence within that image's subsequence.
export function attachSummaryItems<T extends {relationshipId?:string;type:string}>(zoom:PptxZoom,shapes:T[]) {
  const pending=[...zoom.items];
  return shapes.map(shape=>{
    if (shape.type!=='image')return shape;
    const index=pending.findIndex(item=>item.relationshipId&&item.relationshipId===shape.relationshipId);
    const items=index<0?[]:pending.splice(index,1);
    return Object.freeze({...shape,zoom:Object.freeze({kind:'summary',summaryItem:true,items:Object.freeze(items)})});
  });
}

export function resolvePptxZoom(zoom:PptxZoom,deck:Deck) {
  const items=zoom.items.map(item=>{
    let targets:string[]=[],status='ready';
    if (zoom.kind==='slide') {
      const pages=deck.slides.filter(page=>page.id===item.slideId);
      if(!item.slideId||pages.length!==1)status=pages.length?'ambiguous-slide':'missing-slide';
      else if(item.creationId!==undefined&&pages[0]?.creationId!==item.creationId)status='creation-mismatch';
      else targets=[item.slideId];
    } else {
      const sections=deck.sections?.filter(section=>section.id.toUpperCase()===item.sectionId?.toUpperCase())??[];
      if(sections.length!==1)status=sections.length?'ambiguous-section':'missing-section';
      else {
        const section=new Set(itemAt(sections, 0).slideIds);
        targets=deck.slides.flatMap(page=>page.id&&section.has(page.id)?[page.id]:[]);
        if(!targets.length)status='empty-section';
      }
    }
    const available=targets.filter(id=>!deck.slides.find(page=>page.id===id)?.hidden);
    if(status==='ready'&&!available.length)status='hidden';
    return {...item,status,slideIds:targets,playback:available};
  });
  return {...zoom,items};
}

// Fallback hyperlinks can still point to a live page after a section is
// removed. Only the current native target may drive navigation or Agent hints.
export function projectZoom(zoom:PptxZoom,deck:Deck) {
  const current=resolvePptxZoom(zoom,deck);
  if(current.kind==='summary'&&!current.summaryItem)return {zoom:current};
  const item=current.items.length===1?current.items[0]:undefined;
  const start=item?.status==='ready'&&deck.slides.find(page=>page.id===item.playback[0]);
  const clickAction=start&&item?{kind:'slide',target:start.partPath,targetSlideId:start.id,
    zoomSlideIds:item.playback,returnToParent:item.returnToParent,tooltip:item.title??item.description}
    :{kind:'unresolved',actionSetting:{kind:'slide'}};
  return {zoom:current,clickAction};
}
