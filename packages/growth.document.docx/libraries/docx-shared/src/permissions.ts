// Document-order ranges are shared by the editor and the native model. A
// named editor or a column grant never implies unrestricted body access.
type Point = {paragraphId:string;offset:number};
type Grant = {start:Point;end:Point};
type Records = Record<string,unknown>;
type Word = {blocks?:unknown;editableRanges?:unknown;settings?:unknown};
const rows = (value:unknown): Records[] => Array.isArray(value) ? value : [];

export function wordPermissionOrder(word: Word) {
  const order=new Map<string,number>();
  function visit(blocks: unknown): void {
    for(const block of rows(blocks)){
      if(block.type==='paragraph' && typeof block.id==='string') order.set(block.id,order.size);
      if(block.type==='table') for(const row of rows(block.rows)) for(const cell of rows(row.cells)) visit(cell.blocks);
    }
  }
  visit(word.blocks);
  return order;
}

function point(value:unknown):value is Point {
  const p=value as Point|undefined;
  return typeof p?.paragraphId==='string' && Number.isSafeInteger(p.offset) && p.offset>=0;
}

export function wordPublicRanges(word: Word):Grant[]{
  return rows(word.editableRanges).flatMap(r=>r.group==='everyone' && !r.editor &&
    r.colFirst===undefined && r.colLast===undefined && point(r.start) && point(r.end)
    ? [{start:r.start,end:r.end}] : []);
}

export function wordReadOnlyPermission(word: Word) {
  const settings=word.settings as {documentProtection?:{edit?:string;enforcement?:boolean;formatting?:boolean}}|undefined;
  const protection=settings?.documentProtection;
  if (!protection?.enforcement || protection.edit!=='readOnly') return;
  const order=wordPermissionOrder(word);
  const ranges=wordPublicRanges(word);
  const allows=(id:unknown,from:unknown,to:unknown)=>{
    if(typeof id!=='string' || typeof from!=='number' || typeof to!=='number' || !Number.isSafeInteger(from) ||
      !Number.isSafeInteger(to) || from<0 || to<from)return false;
    const selected=order.get(id);
    if(selected===undefined)return false;
    return ranges.some(({start,end})=>{
      const first=order.get(start.paragraphId),last=order.get(end.paragraphId);
      return first!==undefined && last!==undefined && (first<selected || first===selected && start.offset<=from)
        && (last>selected || last===selected && to<=end.offset);
    });
  };
  function comparison(edit: Records) {
    if (edit.kind!=='text' && edit.kind!=='run-format') return false;
    if (protection?.formatting && (edit.kind==='run-format' || rows(edit.runs).some(run=>Object.keys(run).some(k=>k!=='text')))) return false;
    return allows(edit.paragraphId,edit.start,edit.end);
  }
  return {allows,comparison};
}
