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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
// This projection never manufactures an edit target spanning two physical paragraphs.
type Part = { rect: readonly number[]; selection?: Record<string, unknown> };
type Block = { id: string; text: string; role: string; confidence: string; parts: Part[]; listItem?: boolean };
type Bookmark = { title: string; id?: string; pageNumber?: number; items: Bookmark[] };

export function outlineHeadings(items: Bookmark[]) {
  const headings=new Map<number, Map<string, {level:number;bookmark?:string}>>();
  const walk=(entries:Bookmark[],level:number)=>{
    for (const b of entries) {
      if (b.pageNumber && b.title && b.title.length<=256) {
        const titles=headings.get(b.pageNumber)??new Map<string, { level: number; bookmark?: string; }>();
        titles.set(b.title.trim().normalize('NFC'),{level,...optionalField('bookmark', b.id)});
        headings.set(b.pageNumber,titles);
      }
      if (b.items.length) walk(b.items,level+1);
    }
  };
  walk(items,1);
  return headings;
}

type Section<T> = { page: number; pageId: string; height: number; width: number; blocks: T[] };
type Region = { kind: string; bookmark?: string; reason: string; peerPage?: number; level?: number; marker?: string };
type Endpoint = { page: number; pageId: string; id: string; selections: Record<string, unknown>[] };
type Tail = { text: string; endpoint: Endpoint; region: Region; left: number; size: number };

const numbered = /^\s*(\d{1,4}(?:\.\d{1,4}){0,5})[.)、]\s/u;
const pageNumber = /^(?:(?:p(?:age)?\.?|folio|第)\s*)?([0-9]{1,7})(?:\s*(?:of|\/|共)\s*[0-9]{1,7})?\s*页?$/iu;

function endpoint<T extends Block>(section: Section<T>, block: T): Endpoint {
  return { page: section.page, pageId: section.pageId, id: block.id,
    selections: block.parts.flatMap(part => part.selection ? [part.selection] : []) };
}

function margin<T extends Block>(section: Section<T>, block: T) {
  const first = block.parts[0];
  if (!first || block.text.length>256 || block.confidence==='low' || !['line','Artifact'].includes(block.role)) return;
  const [x,y,,top] = first.rect;
  if (x===undefined || y===undefined || top===undefined) return;
  const side = y >= section.height*.94 ? 'header' : top <= section.height*.06 ? 'footer' : undefined;
  if (!side || !block.parts.every(p=>side==='header' ? itemAt(p.rect, 1)>=section.height*.94 : itemAt(p.rect, 3)<=section.height*.06)) return;
  const text = block.text.normalize('NFC').replace(/\s+/gu,' ').trim();
  if (!text) return;
  const number = pageNumber.exec(text);
  const key = number?.[1] ? text.replace(number[1], '#') : text;
  return {key,side,x:x/section.width,y:y/section.height,number:number ? Number(number[1]) : undefined};
}

function role(block:Block, height:number, heading?: {level:number;bookmark?:string}): Region {
  const {text}=block;
  if (/^(H[1-6]?|Title)$/u.test(block.role)) return {kind:'heading',reason:'structure'};
  if (heading && block.role==='line' && block.confidence!=='low') return {kind:'heading',reason:'outline-destination-and-title',...heading};
  if (block.role==='Note' || block.role==='Caption') return {kind:block.role.toLowerCase(),reason:'structure'};
  const list=numbered.exec(text);
  if (list?.[1]) return {kind:'list-item',reason:'numbered',level:list[1].split('.').length,marker:list[1]};
  if (block.listItem) return {kind:'list-item',reason:'list-marker'};
  const note=/^\s*\[(\d{1,4})\]\s/u.exec(text);
  if (note && itemAt(itemAt(block.parts,0).rect,3)<height*.2) return {kind:'note',reason:'footnote-marker',...optionalField('marker', note[1])};
  if (/^\s*(?:Figure|Fig\.|Table|图|表)\s*\d+[.:：\s]/iu.test(text)) return {kind:'caption',reason:'caption-marker'};
  if (/(?:\s|\()(?:continued|续表|续)\)?$/iu.test(text) && itemAt(itemAt(block.parts,0).rect,1)>height*.7) {
    return {kind:'continued-title',reason:'continued-marker'};
  }
  return {kind:'body',reason:'unclassified'};
}

function continuation(last:Tail, next:Tail) {
  if (last.endpoint.page+1!==next.endpoint.page || !last.endpoint.selections.length || !next.endpoint.selections.length ||
      Math.abs(last.size-next.size)>Math.min(last.size,next.size)*.2 || Math.abs(last.left-next.left)>next.size*1.2) return;
  const from=last.endpoint, to=next.endpoint;
  if (last.region.kind==='list-item' && next.region.kind==='list-item' && last.region.level===1 && next.region.level===1 &&
    Number(last.region.marker)+1===Number(next.region.marker)) return {kind:'list',from,to,readOnly:true};
  if (last.region.kind!=='body' || next.region.kind!=='body' || last.text.length+next.text.length>4096) return;
  const hyphen=/\p{L}[-\u00ad]$/u.test(last.text) && /^\p{Ll}/u.test(next.text);
  const wrap=/\p{Ll}$/u.test(last.text) && /^\p{Ll}/u.test(next.text);
  if (hyphen || wrap) return {kind:hyphen?'hyphen':'wrap',from,to,readOnly:true,confidence:'inferred',
    text:(hyphen ? last.text.slice(0,-1) : last.text+' ')+next.text};
  return undefined;
}

// Keep only one page of full paragraphs plus the previous page's marginalia.
// Never compare across a skipped or inaccessible page.
export function paragraphRegions<T extends Block>(omit:boolean, emit:(item:T & {region:Region})=>boolean, headings: ReturnType<typeof outlineHeadings>) {
  const margins=(s:Section<T>)=>{
    const map=new Map<string,NonNullable<ReturnType<typeof margin>>[]>();
    for (const b of s.blocks) {
      const edge=margin(s,b);
      if (!edge) continue;
      const items=map.get(edge.key)??[];
      // Highly repetitive graphics are insufficient evidence of a running header.
      if (items.length<4) items.push(edge);
      map.set(edge.key,items);
    }
    return map;
  };
  let previous: {page:number; edges:ReturnType<typeof margins>} | undefined;
  let pending:Section<T>|undefined;
  let last:Tail|undefined;
  return (next?:Section<T>)=>{
    const s=pending;
    pending=next;
    if (!s) return true;
    const peers=[previous,next && {page:next.page,edges:margins(next)}];
    let first=true;
    const references=new Map<string,Endpoint>();
    for (const b of s.blocks) {
      const edge=margin(s,b);
      const peer=edge && peers.find(p=>p && Math.abs(p.page-s.page)===1 && (p.edges.get(edge.key)?.length??0)<4 &&
        p.edges.get(edge.key)?.some(e=>e.side===edge.side &&
        Math.abs(e.x-edge.x)<.02 && Math.abs(e.y-edge.y)<.01 &&
        (edge.number===undefined ? e.number===undefined : e.number===edge.number+p.page-s.page)));
      if (peer && omit) continue;
      const region:Region=edge && peer ? {kind:edge.number===undefined ? edge.side : 'page-number',
        reason:'repeated-margin',peerPage:peer.page} : role(b,s.height,headings.get(s.page)?.get(b.text.trim().normalize('NFC')));
      const here=endpoint(s,b);
      const anchor=region.kind==='note' && region.marker ? references.get(region.marker) : undefined;
      let link: ReturnType<typeof continuation>;
      if (region.kind==='body' || region.kind==='list-item') {
        for (const marker of b.text.matchAll(/\[(\d{1,4})\]/gu)) if (marker[1]) references.set(marker[1],here);
        const rect=itemAt(b.parts, first ? 0 : b.parts.length-1).rect;
        const tail={text:b.text,endpoint:here,region,left:itemAt(rect, 0),size:itemAt(rect, 3)-itemAt(rect, 1)};
        if (first && last && b.confidence!=='low' && itemAt(rect, 1)>s.height*.72) link=continuation(last,tail);
        first=false;
        const end=itemAt(b.parts,b.parts.length-1).rect;
        last=b.confidence!=='low' && itemAt(end, 1)<s.height*.28 ? {...tail,left:itemAt(end, 0),size:itemAt(end, 3)-itemAt(end, 1)} : undefined;
      }
      if (!emit({...b,region,...(link?{continuation:link}:{}),...(anchor?{noteAnchor:anchor}:{})})) return false;
    }
    previous={page:s.page,edges:margins(s)};
    return true;
  };
}
