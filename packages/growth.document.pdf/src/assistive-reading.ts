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
import { object, isObject, isList } from '@mokrew/contracts/field-values';
type Row=Record<string,unknown>;
const rows=(v:unknown):Row[]=>isList(v) ? v.filter(isObject) : [];
const pick=(v:Row,names:string)=>Object.fromEntries(names.split(' ').flatMap(k=>v[k]===undefined?[]:[[k,v[k]]]));

// Local assistive reading uses a single projected AST page. Never carry the
// display list, resources, credentials, edit targets or unrelated tag branches.
export function assistivePage(snapshot:Row) {
  const page=rows(snapshot.pages)[0];
  if(!page || page.unreadableContent) throw new Error('无法辅助阅读所选 PDF 页面。');
  const pageId=String(object(page.astSelection).nodeId??'').replace(/^pdf:page:/u,'');
  const items=rows(page.textItems);
  const markedContent=rows(page.markedContent).map(item=>pick(item,'elementIds'));
  const marked=new Set(markedContent.flatMap(item=>isList(item.elementIds)?item.elementIds:[]));
  const elements=rows(object(snapshot.logicalStructure).elements);
  const byId=new Map(elements.map(node=>[node.id,node]));
  const kept=new Set<unknown>();
  const blankCells=new Set(elements.filter(element=>pageId && element.pageRef===pageId && !rows(element.kids).length &&
    ['TH','TD'].includes(String(object(element.effectiveRole).role??element.type))).map(element=>element.id));
  for(let id of [...items.map(item=>item.structureElementId),...marked,...blankCells]) {
    while(id && !kept.has(id) && byId.has(id)) {
      kept.add(id);
      id=byId.get(id)?.treeParentId;
    }
  }
  // Carry only ordinal positions needed to interleave text and inline tags on this page.
  const childRanks=new Map<unknown,Map<unknown,number>>();
  const textRanks=new Map<unknown,Map<unknown,number>>();
  const branches=elements.filter(item=>kept.has(item.id));
  for(const item of branches) {
    const children=new Map<unknown,number>(),text=new Map<unknown,number>();
    rows(item.kids).forEach((kid,index)=>{
      if(kid.kind==='element' && kid.ref) children.set(kid.ref,index);
      if((kid.kind==='mcid'||kid.kind==='marked-content'&&!kid.streamRef) && (!kid.pageRef||kid.pageRef===pageId)) text.set(kid.mcid,index);
    });
    if(children.size) childRanks.set(item.id,children);
    if(text.size) textRanks.set(item.id,text);
  }
  const textItems=items.map(item=>({
    ...pick(item,'structureElementId actualText text y readingLine'),
    readingRank:textRanks.get(item.structureElementId)?.get(object(item.semanticTag).mcid),
  }));
  // Join only this page's OBJR children. Never expose the raw action, a URI,
  // a file name or a script through the assistive reading projection.
  const links=new Map(rows(page.annotations).filter(item=>item.subtype==='Link' && item.ref && !(Number(item.flags)&35))
    .map(item=>[item.ref,item]));
  function localTarget(node:Row) {
    if (object(node.effectiveRole).role!=='Link') return;
    let target:{page:number; id?:string}|undefined;
    for (const child of rows(node.kids)) {
      if (child.kind!=='object' || child.pageRef && pageId && child.pageRef!==pageId) continue;
      const link=links.get(child.ref);
      if (!link) continue;
      if (link.action && object(link.action).type!=='GoTo') return;
      const destination=object(link.destination);
      const page=destination?.pageNumber;
      if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1) return;
      const structure=object(destination.structureDestination);
      const ref=structure?.elementRef;
      const id=typeof ref==='string' && structure?.pageNumber===page && byId.has('struct:'+ref)
        ? 'struct:'+ref : undefined;
      if (target && (target.page!==page || target.id!==id)) return;
      target={page,...(id?{id}:{})};
    }
    return target;
  }
  const structure=branches.map(item=>({
    localTarget:localTarget(item),
    readingRank:childRanks.get(item.treeParentId)?.get(item.ref),
    ...(blankCells.has(item.id)?{blankCell:true}:{}),
    ...pick(item,'id structureId treeParentId effectiveRole type effectiveLanguage language'),
    ...(marked.has(item.id)?pick(item,'alternateDescription actualText'):{}),
    attributes:rows(item.effectiveAttributes??item.attributes).map(attr=>({
      owner:attr.owner,values:pick(object(attr.values),'ListNumbering TextPosition WritingMode Checked checked Role Desc Summary Short Scope Headers RowSpan ColSpan'),
    })),
  }));
  const annotations=rows(page.annotations).filter(item=>item.subtype==='Widget' && !(Number(item.flags)&35))
    .map(item=>pick(item,'id subtype flags'));
  const ids=new Set(annotations.map(item=>item.id));
  const formFields=rows(snapshot.formFields).flatMap(item=>{
    const widgets=rows(item.widgets).filter(widget=>ids.has(widget.id)).map(widget=>({id:widget.id}));
    if(item.terminal===false || !widgets.length) return [];
    return [{...pick(item,'alternateName name type flags'),widgets,
      ...(item.type==='Tx' && (Number(item.flags)&8192) ? {} : pick(item,'value'))}];
  });
  return {astRevision:snapshot.astRevision,documentLanguage:snapshot.documentLanguage,logicalStructure:{elements:structure},formFields,
    pages:[{textItems,markedContent,annotations,readingOrder:page.readingOrder}]};
}
