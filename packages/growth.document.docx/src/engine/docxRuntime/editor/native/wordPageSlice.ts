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
import { cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { findRelatedWordPart } from './wordDocumentEditor.part03.js';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { paragraphId, wordParagraphs } from './wordDocumentEditor.part04.js';
import { directWordChild, isWord, wordElement } from './wordDocumentEditor.part09.js';
import type { NativeElement as Element } from '../../ast/wordNodes.js';

type Boundary = { id:string; offset?:number };
export type WordPageSlice = { first?:Boundary; stopBefore?:Boundary };

const elements = (node:Element):Element[] => node.children.filter((item):item is Element=>item.kind==='element');
const within = (node:Element,kind:string):Element[] => findOoxmlElements(node,node.name.namespaceUri,kind);
const is = (node:Element['children'][number],kind:string) => node.kind==='element' && isWord(node,kind);
const child = (node:Element,kind:string):Element|undefined => directWordChild(node,kind);
const attr = (node:Element,key:string):string|undefined => getOoxmlAttribute(node,node.name.namespaceUri,key);

// Operate on the private document draft. The two boundaries point into the
// unmodified source story, including paragraphs nested in table cells.
type DraftContext = import('../../wordTypes.js').WordAstContext;
export function sliceWordPages(context:DraftContext, range:WordPageSlice) {
  const body:Element=context.body;
  const blocks=elements(body).filter(node=>!isWord(node,'sectPr'));
  const section=(node:Element) => {
    const p=isWord(node,'p')&&child(node,'pPr');
    return p ? child(p,'sectPr') : undefined;
  };
  const nodes:Element[]=wordParagraphs(context);
  const parents=new Map<Element,Element>();
  const visit=(node:Element)=>{for(const el of elements(node)){parents.set(el,node);visit(el)}};
  visit(body);
  function locate(point:Boundary){
    const {id,offset=0}=point;
    const matches=nodes.filter((p,i)=>paragraphId(p,i)===id);
    if(matches.length!==1 || !Number.isSafeInteger(offset) || offset<0)throw new Error('无法定位分页边界，请刷新文档。');
    const p=itemAt(matches, 0);
    let node=p,row:Element|undefined;
    while(parents.get(node)&&parents.get(node)!==body){
      if(isWord(node,'tr'))row=node;
      const parent=parents.get(node);
      if (!parent) break;
      node=parent;
    }
    const index=blocks.indexOf(node);
    if(index<0 || node!==p && offset)throw new Error('此页从嵌套对象内部开始，请选择完整对象。');
    if(row && !isWord(node,'tbl'))throw new Error('该行位于嵌套表格中，请扩大范围。');
    return {p,offset,index,row};
  }
  const first=range.first&&locate(range.first), stop=range.stopBefore&&locate(range.stopBefore);
  const a=first?.index??0, b=stop ? stop.index+Number(!!stop.row||!!stop.offset) : blocks.length;
  if(b<=a)throw new Error('所选页段没有正文内容。');
  const chosen=blocks.slice(a,b);
  const trimRows=(table:Element)=>{
    const rows=elements(table).filter(node=>isWord(node,'tr'));
    const from=first?.row&&first.index===blocks.indexOf(table) ? rows.indexOf(first.row) : 0;
    const to=stop?.row&&stop.index===blocks.indexOf(table) ? rows.indexOf(stop.row) : rows.length;
    if(from<0||to<0||from>to)throw new Error('无法定位表格的分页行。');
    if(to===from){chosen.splice(chosen.indexOf(table),1);return}
    const repeated=rows.slice(0,from).filter(r=>{
      const props=child(r,'trPr'),head=props&&child(props,'tblHeader');
      return head && !['false','off','0'].includes(attr(head,'val')??'');
    });
    const keep=new Set([...repeated,...rows.slice(from,to)]);
    table.children=table.children.filter(r=>r.kind!=='element'||!is(r,'tr')||keep.has(r));
  };
  for(const node of [...chosen])if(isWord(node,'tbl'))trimRows(node);
  function trimParagraph(p:Element,from:number,to:number|undefined) {
    const props=child(p,'pPr');
    const content=p.children.filter(n=>n!==props);
    const length=content.reduce((n,item)=>n+wordVisibleTextLength(item),0);
    if(from>length||to!==undefined&&(to>length||from>=to))throw new Error('分页文字位置已变化。');
    const prefix=to===undefined?content:splitWordChildrenAtOffset(context,content,to).before;
    const slice=from?splitWordChildrenAtOffset(context,prefix,from).after:prefix;
    p.children=props?[props,...slice]:slice;
  }
  if(first?.offset)trimParagraph(first.p,first.offset,first.p===stop?.p?stop.offset:undefined);
  if(stop?.offset && (!first?.offset || first.p!==stop.p))trimParagraph(stop.p,0,stop.offset);
  const pageBreak=(p:Element) => isWord(p,'p') && !section(p) && within(p,'br').some(n=>attr(n,'type')==='page')
    && !within(p,'t').length && !within(p,'drawing').length;
  while(chosen.length && pageBreak(itemAt(chosen, 0)))chosen.shift();
  while(chosen.length && pageBreak(itemAt(chosen, chosen.length - 1)))chosen.pop();
  if(!chosen.length)throw new Error('此范围只有空白分页，请选择包含正文的页段。');
  const last=itemAt(chosen, chosen.length - 1);
  // A paragraph ends its current section. With a cut in the middle of a
  // section, copy the next section properties, not the document's final one.
  const ending=blocks.slice(blocks.indexOf(last)).map(section).find(Boolean) ?? child(body,'sectPr');
  const final:Element=ending?cloneOoxmlNode(ending):wordElement(context,'sectPr');
  const props=child(last,'pPr');
  if(props && section(last)){
    props.children=props.children.filter(node=>!is(node,'sectPr'));
    if(!props.children.length)last.children=last.children.filter(node=>node!==props);
    if(chosen.length>1 && !elements(last).length)chosen.pop();
  }
  const leading=chosen.map(section).find(Boolean)??final;
  // Omitted page stories inherit from the previous section. The predecessor
  // may no longer be in the output, so materialize its effective references.
  const inherited=new Map<string,Element>();
  const stories=(sec:Element)=>elements(sec).filter(n=>isWord(n,'headerReference')||isWord(n,'footerReference'));
  const key=(ref:Element)=>ref.name.localName+':'+attr(ref,'type');
  for(const p of blocks.slice(0,a)){
    const sec=section(p);
    if(sec)for(const ref of stories(sec))inherited.set(key(ref),ref);
  }
  for(const ref of stories(leading))inherited.delete(key(ref));
  leading.children.unshift(...Array.from(inherited.values(),ref=>cloneOoxmlNode(ref)));
  body.children=[...chosen,final];
  // A detached page must not retain the text of unreferenced notes.
  for(const kind of ['footnote','endnote']){
    const path=findRelatedWordPart(context.partChanges,context.partPath,new RegExp('/'+kind+'s$','u'));
    if(!path)continue;
    const keep=new Set(within(body,kind+'Reference').map(ref=>attr(ref,'id')));
    const tree=context.partChanges.read(path),root=tree.children.find(el=>el.kind==='element');
    if(!root)throw new Error('无法读取注释。');
    const saved=root.children.filter(el=>el.kind!=='element'||!isWord(el,kind)||
      !['normal',undefined].includes(attr(el,'type'))||keep.has(attr(el,'id')));
    if(saved.length!==root.children.length){root.children=saved;context.partChanges.write(path,tree)}
  }
}
