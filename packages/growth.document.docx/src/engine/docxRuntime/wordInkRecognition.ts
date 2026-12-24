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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { INKML_NAMESPACE as ink } from '@mokrew/document/opc/ooxml/ink-ml';
import { docxSharedValue } from './ast/sharedValues.js';
import type { NativeElement as Element } from './ast/wordNodes.js';

const emma='http://www.w3.org/2003/04/emma';
const recognition='http://schemas.microsoft.com/ink/2010/main';
const types=new Set(('root unclassifiedInk writingRegion analysisHint object inkDrawing image paragraph line inkBullet inkWord textWord '+
  'customRecognizer mathRegion mathEquation mathStruct mathSymbol mathIdentifier mathOperator mathNumber nonInkDrawing groupNode mixedDrawing').split(' '));
const children=(node:Element)=>node.children.filter((n):n is Element=>n.kind==='element');
const direct=(node:Element,uri:string,name:string)=>children(node).filter(n=>n.name.namespaceUri===uri && n.name.localName===name);
const attr=(node:Element,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const guid=(value:string)=>docxSharedValue('Guid',value,false);
const only=(node:Element,names:string[])=>node.attributes.every(a=>a.name.namespaceUri===ns.xmlns ||
  a.name.namespaceUri==='' && names.includes(a.name.localName));

export type Recognition={interpretationId:string; groupId?:string; type:string; id?:string; shapeName?:string;
  alternatives:string[]; properties:{type?:string; bytes:number}[]};
type Target={owner:Element; node:Element; detail:Recognition};

const emmaElement=(node:Element,key:string)=>node.name.namespaceUri===emma && node.name.localName===key;
const inkMode=(node:Element)=>getOoxmlAttribute(node,emma,'mode')==='ink';
const structured=(node:Element)=>node.children.every(c=>c.kind==='element' || c.kind==='text' && !c.value.trim());
const emmaAttributes=(node:Element,keys:string[])=>node.attributes.every(a=>a.name.namespaceUri===ns.xmlns ||
  a.name.namespaceUri==='' && a.name.localName==='id' || a.name.namespaceUri===emma && keys.includes(a.name.localName));

// The ink content part profile wraps the context and its recognition
// alternatives in one EMMA document. Only remove it as a complete unit.
function interpretations(annotation:Element){
  const [body,...more]=children(annotation);
  if (!body || more.length) return [];
  // A context extension may also directly annotate an interpretation.
  if (emmaElement(body,'interpretation')) return [{owner:body,alternatives:[] as string[],wrapped:false}];
  if (!emmaElement(body,'emma') || attr(body,'version')!=='1.0' || !only(body,['version']) ||
      !only(annotation,[]) || !structured(annotation) || !structured(body)) return [];
  const [owner,choices,...rest]=children(body);
  if (!owner || !choices || rest.length || !emmaElement(owner,'interpretation') ||
      !emmaAttributes(owner,['mode','medium']) || !structured(owner) || children(owner).length!==1 ||
      !emmaElement(choices,'one-of') || attr(choices,'disjunction-type')!=='recognition' ||
      !only(choices,['disjunction-type','id']) || !structured(choices)) return [];
  const alternatives:string[]=[];
  let ceiling=1;
  for(const option of children(choices)){
    const [literal,...others]=children(option);
    if (!literal || others.length || !emmaElement(option,'interpretation') ||
        !emmaAttributes(option,['mode','medium','confidence']) || !structured(option) ||
        !emmaElement(literal,'literal') || !only(literal,[]) || literal.children.some(c=>c.kind!=='text')) return [];
    const confidence=getOoxmlAttribute(option,emma,'confidence');
    if (confidence!==undefined){
      if (!/^(?:0(?:\.\d+)?|1(?:\.0+)?)$/u.test(confidence) || Number(confidence)>ceiling) return [];
      ceiling=Number(confidence);
    }
    alternatives.push(literal.children.map(c=>c.kind==='text'?c.value:'').join(''));
  }
  return alternatives.length?[{owner,alternatives,wrapped:true}]:[];
}

// An EMMA interpretation identifies recognized content. It is unrelated
// to an InkML context that supplies channels and brush references.
function targets(root:Element):Target[] {
  const pending=direct(root,ink,'traceGroup');
  const result:Target[]=[];
  const seen=new Set<string>(),ambiguous=new Set<string>();
  for(let i=0;i<pending.length;i++){
    const group=itemAt(pending, i);
    for(const nested of direct(group,ink,'traceGroup'))pending.push(nested);
    const groupId=getOoxmlAttribute(group,ns.xml,'id');
    for(const annotation of direct(group,ink,'annotationXML'))for(const {owner,alternatives,wrapped} of interpretations(annotation)){
      const interpretationId=attr(owner,'id');
      if (!inkMode(owner) || !interpretationId || !docxSharedValue('XmlName',interpretationId,false)) continue;
      if (seen.has(interpretationId)) ambiguous.add(interpretationId);
      seen.add(interpretationId);
      const [node,...rest]=direct(owner,recognition,'context');
      if (!node || rest.length || !only(node,['type','id','shapeName']) ||
          node.children.some(c=>c.kind==='text' && c.value.trim())) continue;
      const type=attr(node,'type'),id=attr(node,'id'),shapeName=attr(node,'shapeName');
      if (!type || !types.has(type) && !guid(type) || id!==undefined && !guid(id) ||
          shapeName!==undefined && !['inkDrawing','nonInkDrawing','mixedDrawing'].includes(type)) continue;
      const properties:Recognition['properties']=[];
      const data=children(node);
      for(const item of data){
        if (item.name.namespaceUri!==recognition || item.name.localName!=='property' || !only(item,['type']) || children(item).length) break;
        const key=attr(item,'type');
        const value=item.children.map(c=>c.kind==='text'?c.value:'').join('').trim();
        if (key!==undefined && !guid(key) || !/^(?:[0-9a-fA-F]{2})*$/u.test(value)) break;
        properties.push({...(key?{type:key}:{}),bytes:value.length/2});
      }
      if (properties.length!==data.length) continue;
      result.push({owner:wrapped?group:owner,node:wrapped?annotation:node,detail:{interpretationId,type,properties,alternatives,...(id?{id}:{}),...(groupId?{groupId}:{}),
        ...(shapeName!==undefined?{shapeName}:{})}});
    }
  }
  return result.filter(t=>!ambiguous.has(t.detail.interpretationId));
}

export function inkRecognitions(root:Element) {
  return targets(root).map(t=>t.detail);
}

export function removeInkRecognition(root:Element,request:Recognition) {
  const target=targets(root).find(({detail:d})=>d.interpretationId===request?.interpretationId);
  if (!target || target.detail.type!==request.type || target.detail.id!==request.id ||
      target.detail.groupId!==request.groupId || target.detail.shapeName!==request.shapeName ||
      !isList(request.alternatives) || target.detail.alternatives.length!==request.alternatives.length ||
      !target.detail.alternatives.every((v,i)=>v===request.alternatives[i]) ||
      !isList(request.properties) || target.detail.properties.length!==request.properties.length ||
      !target.detail.properties.every((p,i)=>p.type===request.properties[i]?.type && p.bytes===request.properties[i]?.bytes)) {
    throw new Error('墨迹识别结果已更改，或无法单独移除');
  }
  const {owner,node}=target;
  owner.children.splice(owner.children.indexOf(node),1);
}
