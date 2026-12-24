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
import { itemAt } from '@mokrew/contracts/field-values';
import { documentElement,type ElementNode } from './xmlNodes.js';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

// No external document access or XPath execution. Accept only absolute
// element paths, optional positive indexes, and a final attribute.
export function localXmlValues(xml:string,path:string,report?:Record<string,string|number>):string[]|undefined {
  const fail=(reason:string)=>{if(report)report.reason=reason;return undefined;};
  if(report)Object.assign(report,{inputLength:xml.length,pathLength:path.length});
  if(xml.length>32767)return fail('input-limit');
  if(path.length>512)return fail('path-limit');
  if(/<!|<\?/u.test(xml))return fail('declarations-blocked');
  if(!path.startsWith('/'))return fail('unsupported-path');
  if(path.includes(':')||/\sxmlns(?:\s*=|:)/u.test(xml))return fail('unsupported-namespace');
  const descendants=path.startsWith('//');
  const steps=path.slice(descendants?2:1).split('/');
  if(steps.length>32)return fail('depth-limit');
  if(steps.some(s=>!s))return fail('unsupported-path');
  const attribute=steps.at(-1)?.startsWith('@')?steps.pop()?.slice(1):undefined;
  if(descendants&&steps.length!==1)return fail('unsupported-path');
  if(!steps.length||attribute!==undefined&&!/^[A-Za-z_][\w.-]*$/u.test(attribute))return fail('unsupported-path');
  try{
    const doc=parseOoxmlXml(xml,'local formula');
    let nodes:ElementNode[]=[documentElement(doc as Parameters<typeof documentElement>[0])];
    if(descendants){
      const tag=itemAt(steps, 0);
      if(!/^[A-Za-z_][\w.-]*$/u.test(tag))return fail('unsupported-path');
      const stack=[itemAt(nodes, 0)];
      nodes=[];
      while(stack.length){
        const node=stack.pop();
        if (!node) break;
        if(!node.name.namespaceUri&&node.name.localName===tag)nodes.push(node);
        if(nodes.length>4096)return fail('result-limit');
        for(let i=node.children.length-1;i>=0;i--){
          const child=itemAt(node.children, i);
          if(child.kind==='element')stack.push(child);
        }
      }
      steps.length=0;
    }
    for(const [i,s] of steps.entries()){
      const m=/^([A-Za-z_][\w.-]*)(?:\[([1-9]\d*)\])?$/u.exec(s);
      if(!m)return fail('unsupported-path');
      nodes=nodes.flatMap(parent=>{
        const group=(i===0?[parent]:parent.children).filter((x):x is typeof parent=>
          x.kind==='element' && !x.name.namespaceUri && x.name.localName===m[1]);
        return m[2]?group.slice(+m[2]-1,+m[2]):group;
      });
      if(nodes.length>4096)return fail('result-limit');
      if(!nodes.length)return fail('no-match');
    }
    const result:string[]=[];
    for(const node of nodes){
      if(attribute!==undefined){
        const attr=node.attributes.find(a=>!a.name.namespaceUri && a.name.localName===attribute);
        if(attr)result.push(attr.value);
      }else{
        if(node.children.some(x=>x.kind==='element'))return fail('mixed-content');
        result.push(node.children.map(x=>x.kind==='text'||x.kind==='cdata'?x.value:'').join(''));
      }
    }
    if(!result.length)return fail('no-match');
    if(report)Object.assign(report,{reason:'matched',matches:result.length});
    return result;
  }catch{return fail('invalid-xml');}
}
