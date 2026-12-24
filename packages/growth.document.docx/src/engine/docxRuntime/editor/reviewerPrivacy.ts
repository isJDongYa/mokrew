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
import { OOXML_NAMESPACE as ns, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { visitOoxmlElements, type OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { namespaceUri:string; localName:string; prefix:string; qualifiedName:string };
type Node = { name:Name; attributes:{name:Name;value:string}[]; children:{kind:string;name?:Name;value?:string}[] };
const people = 'http://schemas.microsoft.com/office/word/2012/wordml';
const revisions = /^(?:ins|del|moveFrom|moveTo|moveFromRangeStart|moveToRangeStart|cellIns|cellDel|cellMerge|numberingChange|(?:pPr|rPr|tblPr|tblGrid|tblPrEx|trPr|tcPr|sectPr)Change|customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart)$/u;

// Restrict the operation to review data owned by this document. Author-like
// attributes on drawings, citations and arbitrary vendor elements are not people.
export function anonymizeReviewers(parts:OoxmlPartDrafts, paths:ReadonlySet<string>){
  const aliases=new Map<string,string>();
  for(const path of paths){
    const tree=parts.read(path);
    let changed=false;
    visitOoxmlElements(tree,(item:Node)=>{
      const {namespaceUri:uri,localName:key}=item.name;
      const person=uri===people&&key==='person';
      if(!person && !((uri===ns.wordprocessingml || uri===ns.strictWordprocessingml)
        &&(key==='comment'||revisions.test(key)))) return;
      const attr=item.attributes.find(a=>a.name.namespaceUri===uri&&a.name.localName==='author');
      if(attr){
        const alias=aliases.get(attr.value)??'Reviewer '+(aliases.size+1);
        aliases.set(attr.value,alias);
        if(attr.value!==alias){ setOoxmlAttribute(item,attr.name,alias); changed=true; }
      }
      const initials=item.attributes.find(a=>a.name.namespaceUri===uri&&a.name.localName==='initials');
      if(initials){ setOoxmlAttribute(item,initials.name,undefined); changed=true; }
      if(person) for(let k=item.children.length-1;k>=0;k--){
        const name=itemAt(item.children, k).name;
        if(name?.namespaceUri===people&&name.localName==='presenceInfo'){
          item.children.splice(k,1);
          // Removing the element can leave two adjacent indentation nodes.
          // A cold XML parse sees their combined text as a single node.
          const before=item.children[k-1],after=item.children[k];
          if(before?.kind==='text'&&after?.kind==='text'){
            before.value=(before.value??'')+(after.value??'');
            item.children.splice(k,1);
          }
          changed=true;
        }
      }
    });
    if(changed)parts.write(path,tree);
  }
}
