// OOXML §17.6.12. A page uses the first applicable heading it contains, or
// the nearest preceding one in its section. Only explicitly numbered headings
// can supply a chapter. Footer, header and note paragraphs are never candidates.
type Fields=Record<string,unknown>;
const separators=new Map([['hyphen','‑'],['period','.'],['colon',':'],['emDash','—'],['enDash','–']]);

export function wordChapterNumbers(blocks:readonly Fields[],section:Fields,hidden?:ReadonlySet<number>) {
  const layout=section.pageLayout as Fields|undefined;
  const style=layout?.pageChapterStyle;
  if (typeof style!=='number'||!Number.isInteger(style)||style<1||style>9) return;
  const separator=separators.get(String(layout?.pageChapterSeparator??'hyphen'));
  if (!separator) return;
  const start=Number(section.startBlockIndex??0),end=Number(section.endBlockIndex??blocks.length);
  const byLevel=new Map<number,Map<string,string>>();
  for (let i=start;i<end;i++) {
    const b=blocks[i];
    if (!b||b.type!=='paragraph'||!b.id||hidden?.has(i)) continue;
    const ordinal=(b.listMarker as Fields|undefined)?.chapterNumber;
    if (typeof ordinal!=='string'||!ordinal) continue;
    const level=Number(/^Heading([1-9])$/iu.exec(String(b.styleId))?.[1]??Number(b.outlineLevel)+1);
    if (!Number.isInteger(level)||level<1||level>style) continue;
    if (!byLevel.has(level)) byLevel.set(level,new Map());
    byLevel.get(level)!.set(String(b.id),ordinal+separator);
  }
  if (!byLevel.size) return;
  const headings=byLevel.get(Math.max(...byLevel.keys()))!;
  return (ids:Iterable<string>,previous:string)=>{
    let current:string|undefined;
    for (const id of ids) {
      const prefix=headings.get(id);
      if (prefix) {
        current??=prefix;
        previous=prefix;
      }
    }
    return {current:current??previous,next:previous};
  };
}
