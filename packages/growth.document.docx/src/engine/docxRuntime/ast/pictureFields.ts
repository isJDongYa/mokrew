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
import { docxXmlPartLocations, type DocxXmlPart } from './xmlPart.js';

type Name={localName:string;namespaceUri:string;qualifiedName:string};
type Element={kind:string;name?:Name;attributes?:readonly {name:Name;value:string}[];children?:readonly Element[];value?:string};
const pictures=new Set<string>([ns.picture,ns.strictPicture]);
const drawings=new Set<string>([ns.drawingml,ns.strictDrawingml]);
const groups=new Set(['http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',ns.wordprocessingCanvas]);
const attr=(node:Element|undefined,name:string,uri='')=>node?.attributes?.find(a=>a.name.namespaceUri===uri&&a.name.localName===name)?.value;
const children=(node:Element|undefined)=>node?.children?.filter(n=>n.kind==='element'&&n.name)??[];
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';

function pictureIndex(part:DocxXmlPart){
  const locations=docxXmlPartLocations(part);
  const items:ReturnType<typeof describe>[]=[];
  function describe(node:Element,parent:Element,path:string,expected:string){
    const faults:{path:string;reason:string}[]=[];
    const issue=(path:string,reason:string)=>faults.push({path,reason});
    if(node.name?.namespaceUri!==expected||node.name?.localName!=='pic')issue(path,'picture-namespace');
    const strict=expected===ns.strictPicture;
    const drawing=strict?ns.strictDrawingml:ns.drawingml;
    const rel=strict?ns.strictRelationshipAttributes:ns.relationshipAttributes;
    const owner=parent.name;
    if(owner?.localName==='graphicData'&&owner.namespaceUri===drawing){
      if(attr(parent,'uri')!==expected)issue(path,'graphic-data-uri');
      if(children(parent).filter(c=>c.name?.namespaceUri===expected&&c.name.localName==='pic').length!==1)
        issue(path,'picture-count');
    }else if(!owner||!groups.has(owner.namespaceUri)||!['wgp','grpSp','wpc'].includes(owner.localName)){
      issue(path,'picture-host');
    }
    function sequence(host:Element,key:string,names:string[]){
      const values=new Map<string,Element>();
      let prior=-1;
      for(const child of children(host)){
        if (!child.name) continue;
        const {localName,namespaceUri,qualifiedName}=child.name;
        const position=names.indexOf(localName),address=key+'/'+qualifiedName;
        if(namespaceUri!==expected){
          if(position>=0)issue(address,'child-namespace');
          continue;
        }
        if(position<0){issue(address,'unexpected');continue}
        if(values.has(localName)){issue(address,'duplicate');continue}
        if(position<prior)issue(address,'order');
        values.set(localName,child);prior=position;
      }
      for(const name of names)if(!values.has(name))issue(key+'/'+name,'required');
      if(host.children?.some(c=>c.kind==='text'&&c.value?.trim()))issue(key,'unexpected-text');
      return values;
    }
    const body=sequence(node,path,['nvPicPr','blipFill','spPr']),holder=body.get('nvPicPr');
    const info=holder&&sequence(holder,path+'/nvPicPr',['cNvPr','cNvPicPr']).get('cNvPr');
    const image=children(body.get('blipFill')).find(c=>c.name?.namespaceUri===drawing&&c.name.localName==='blip');
    const span=locations?.get(node);
    return {path,sourceSpan:span&&{...span},namespace:node.name?.namespaceUri,owner:owner?.qualifiedName,
      id:attr(info,'id'),name:attr(info,'name'),description:attr(info,'descr'),embed:attr(image,'embed',rel),link:attr(image,'link',rel),
      status:faults.length?'retained-invalid':'picture',faults};
  }
  function walk(root:Element,parent:Element,key:string){
    const children= root.children??[];
    for(const [index,node] of children.entries()){
      if(node.kind!=='element'||!node.name)continue;
      const {localName,namespaceUri,qualifiedName}=node.name;
      const path=key+'/'+qualifiedName+'['+index+']';
      const uri=parent.name?.localName==='graphicData'&&drawings.has(parent.name.namespaceUri)?attr(parent,'uri'):undefined;
      const transparent=namespaceUri===mc&&['AlternateContent','Choice','Fallback'].includes(localName);
      if(localName==='pic'&&pictures.has(namespaceUri))items.push(describe(node,parent,path,namespaceUri));
      else if(!transparent&&uri&&pictures.has(uri))items.push(describe(node,parent,path,uri));
      walk(node,transparent?parent:node,path);
    }
  }
  walk(part.tree,part.tree,part.path);
  return items;
}
const cache=new WeakMap<DocxXmlPart,ReturnType<typeof pictureIndex>>();
export function docxPictureFields(part:DocxXmlPart,offset:number,limit:number){
  let entries=cache.get(part);
  if(!entries){
    entries=pictureIndex(part);
    if(Object.isFrozen(part))cache.set(part,entries);
  }
  if(!entries.length)return;
  const end=Math.min(offset+limit,entries.length);
  return {offset,total:entries.length,nextOffset:end<entries.length?end:undefined,items:structuredClone(entries.slice(offset,end))};
}
