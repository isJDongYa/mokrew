type Row=Record<string,unknown>;
const rows=(v:unknown):Row[]=>Array.isArray(v) ? v.filter(row=>row && typeof row==='object') : [];
const pick=(v:Row,names:string)=>Object.fromEntries(names.split(' ').flatMap(k=>v[k]===undefined?[]:[[k,v[k]]]));

// Local assistive reading uses a single projected AST page. Never carry the
// display list, resources, credentials, edit targets or unrelated tag branches.
export function assistivePage(snapshot:Row) {
  const page=rows(snapshot.pages)[0];
  if(!page || page.unreadableContent) throw new Error('无法辅助阅读所选 PDF 页面。');
  const textItems=rows(page.textItems).map(item=>pick(item,'structureElementId actualText text y readingLine'));
  const markedContent=rows(page.markedContent).map(item=>pick(item,'elementIds'));
  const marked=new Set(markedContent.flatMap(item=>Array.isArray(item.elementIds)?item.elementIds:[]));
  const elements=rows((snapshot.logicalStructure as Row|undefined)?.elements);
  const byId=new Map(elements.map(node=>[node.id,node]));
  const kept=new Set<unknown>();
  for(let id of [...textItems.map(item=>item.structureElementId),...marked]) {
    while(id && !kept.has(id) && byId.has(id)) {
      kept.add(id);
      id=byId.get(id)?.treeParentId;
    }
  }
  const structure=elements.filter(item=>kept.has(item.id)).map(item=>({
    ...pick(item,'id structureId treeParentId effectiveRole type effectiveLanguage language'),
    ...(marked.has(item.id)?pick(item,'alternateDescription'):{}),
    attributes:rows(item.attributes).map(attr=>({
      owner:attr.owner,values:pick((attr.values as Row)??{},'ListNumbering TextPosition WritingMode Checked checked Role Desc Summary Short Scope Headers RowSpan ColSpan'),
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
