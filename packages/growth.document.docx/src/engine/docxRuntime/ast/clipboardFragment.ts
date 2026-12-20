// Domain data only. No document paths, relationship IDs, unrelated styles,
// hidden text or raw XML should cross the local clipboard boundary.
import { findParagraphLocation } from './documentTree.js';
type Data=Record<string, any>;
const limit=10_000_000;
export function docxClipboardFragment(ast:Data,range:Data,resource:(name:string)=>Uint8Array) {
  const {start,end}=range;
  const {blocks,bookmarks,settings}=ast.word;
  if(settings?.documentProtection?.enforcement||ast.word.trackChanges)return;
  const a=findParagraphLocation(blocks,start?.paragraphId),b=findParagraphLocation(blocks,end?.paragraphId);
  if(!a||!b||a.container!==b.container||a.index>b.index||b.index-a.index>128)return;
  // Ordinary single paragraphs can use HTML. A symbol needs its source
  // code point and font even if the drawn glyph differs from the stored text.
  // A cell has its own paragraph
  // list, so it must never be expanded into adjacent cells or its owner table.
  if(a.index===b.index&&!a.cellId&&!a.paragraph.runs.some((r:Data)=>r.symbol))return;
  const selection=a.container.slice(a.index,b.index+1);
  const indices=new Map<string,number>();
  const paragraphs:Data[]=[],tables:Data[]=[],images:Data[]=[];
  const styles=new Map<string,Data>((ast.word.styleSheet?.styles??[]).map((s:Data)=>[s.id,s]));
  let size=0;
  for(const block of selection){
    if(block.type==='image'&&block.inParagraph)continue;
    if(block.type==='table'){
      const rows:string[][]=[];
      for(const row of block.rows){
        const cells:string[]=[];
        for(const cell of row.cells){
          const [p]=cell.blocks;
          if(cell.colSpan>1||cell.verticalMerge||cell.blocks.length!==1||p.type!=='paragraph'||/[\n\t\r]/u.test(p.text)
            ||p.runs.some((r:Data)=>r.hidden||r.image||r.revision||r.fieldId||r.math))return;
          cells.push(p.text);
        }
        if(cells.length<2||rows.length&&rows[0]!.length!==cells.length)return;
        rows.push(cells);
      }
      if(!rows.length||tables.at(-1)?.after===paragraphs.length-1)return;
      tables.push({after:paragraphs.length-1,rows});
      continue;
    }
    if(block.type!=='paragraph'||block.parentContentControlId)return;
    const from=block.id===start.paragraphId?start.offset:0;
    const to=block.id===end.paragraphId?end.offset:block.text.length;
    if(!Number.isInteger(from)||!Number.isInteger(to)||from<0||to<from||to>block.text.length)return;
    let cursor=0;
    const runs:Data[]=[];
    for(const r of block.runs){
      if(r.hidden||r.revision||r.fieldId||r.math||r.noteReference||r.ruby)return;
      const at=cursor;
      cursor+=r.text.length;
      if(r.image&&at>=from&&(at<to||to===block.text.length&&block.id!==end.paragraphId)){
        const image=r.image,path=image.resourceId;
        const mimeType=ast.container.parts.find((part:Data)=>part.path===path)?.contentType;
        if(!path||!['image/png','image/jpeg','image/gif'].includes(mimeType)||image.placement==='anchor')return;
        const data=resource(path);
        size+=data.length;
        if(size>limit)return;
        images.push({index:paragraphs.length,offset:at-from,base64:Buffer.from(data).toString('base64'),
          mimeType,width:image.width,height:image.height,alt:image.alt});
      }
      if(at>=to||cursor<=from)continue;
      const text=r.text.slice(Math.max(0,from-at),to-at);
      if(!text)continue;
      const format=Object.fromEntries(['bold','italic','fontFamily','asciiFont','eastAsiaFont','complexScriptFont',
        'fontSize','complexScriptFontSize','color','underlineStyle','strike','verticalAlign','characterSpacing']
        .filter(k=>r[k]!==undefined).map(k=>[k,r[k]]));
      const style=styles.get(r.styleId);
      const named=style?.type==='character'
        ? {name:style.name,format:style.runFormat,
          direct:Object.fromEntries(Object.keys(format).filter(key=>r.directFormat?.[key]!==undefined)
            .map(key=>[key,r.directFormat[key]]))}
        : undefined;
      if(r.symbol && text!==r.symbol.character)return;
      const symbol=r.symbol && {codePoint:r.symbol.codePoint,fontFamily:r.symbol.fontFamily,
        ...(r.symbol.extended?{extended:true}:{})};
      runs.push({text,format,href:r.href,...(named?{named}:{}),...(symbol?{symbol}:{})});
    }
    indices.set(block.id,paragraphs.length);
    const style=styles.get(block.styleId);
    const paragraphStyle=style?.type==='paragraph'
      ? { name:style.name,runFormat:style.runFormat,paragraphFormat:style.paragraphFormat } : undefined;
    paragraphs.push({runs,paragraphStyle,numberingId:block.numberingId,numberingLevel:block.numberingLevel,
      listValue:block.listMarker?.fieldCounters?.[block.numberingLevel??0],numberingDefinition:block.numberingDefinition});
  }
  const marks=[];
  for(const b of bookmarks){
    const begin=indices.get(b.startParagraphId),finish=indices.get(b.endParagraphId??b.startParagraphId);
    if(begin===undefined||finish===undefined||begin===0&&b.startOffset<start.offset||
       finish===paragraphs.length-1&&b.endOffset>end.offset)continue;
    marks.push({name:b.name,begin,finish,start:b.startOffset-(begin===0?start.offset:0),end:b.endOffset-(finish===0?start.offset:0)});
  }
  // A text-only selection still needs its per-script fonts and run boundaries.
  // HTML contains the projected glyph fonts, which can differ from the source AST.
  if(!paragraphs.length)return;
  const completeList=start.offset===0 && end.offset===b.paragraph.text.length && !tables.length
    && paragraphs.length>1 && paragraphs.every(p=>p.numberingId && p.numberingDefinition);
  const result={paragraphs,tables,images,marks,...(completeList?{completeList:true}:{})};
  if(JSON.stringify(result).length>16_000_000)return;
  return structuredClone(result);
}
