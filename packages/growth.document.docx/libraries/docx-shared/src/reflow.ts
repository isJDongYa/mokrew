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
import { isList, isObject, object } from './fields.js';
export { docxVerticalParagraph, docxContinuationLimit, initialDocxExtent, docxLineRules, docxOrphanLines, docxConstraintOrigins } from './layout-profile.js';
export { docxLayoutTarget, docxLayoutProfiles, docxReviewTargets, type DocxLayoutProfile } from './compatibility/layout.js';

// Format-specific pagination rules. The device supplies measured line boxes,
// note extents and column geometry, never a second editable paragraph model.
type Fields = Record<string,unknown>;
// The same point measures drive paragraph controls, paper and shape labels.
// An exact source height is not a multiple of the natural line box.
export function docxParagraphLeading(style:Fields, size:number, natural=size*1.2) {
  const line=typeof style.lineSpacing==='number' && Number.isFinite(style.lineSpacing) ? style.lineSpacing : 0;
  return style.lineRule==='exact' ? line : style.lineRule==='atLeast' ? Math.max(natural,line) : natural*(line||1);
}

export function docxParagraphGap(style:Fields, side:'spaceBefore'|'spaceAfter', leading:number) {
  const lines=style[side+'Lines'],points=style[side];
  return style[side+'Auto']===true ? 14 : typeof lines==='number' ? lines*leading : typeof points==='number' ? points : 0;
}

type Size = {height:number; before:number; after:number; tableStart?:number};
type Band = {
  capacity:number; fullHeight:number; offset:number; used:number; tallest:number;
  reserved:number; noteHeight:number; collapsed:number;
};

// A device can round each line box independently. Accumulate the specified
// pitch only when the measurement agrees to within one subpixel per line.
// Keep real extra height from borders, inline objects and minimum-height rules.
export function exactLineExtent(measured:number, pitch:number, quantum:number) {
  if (!(pitch>0) || !Number.isFinite(pitch) || !(quantum>0)) return measured;
  const count=Math.round(measured/pitch);
  return count>0 && Math.abs(measured-count*pitch)<=quantum*count ? count*pitch : measured;
}

// The layout budget is in authored units. A device can snap every line
// independently, including inside a multi-column measurement probe.
export type LineGrid = Readonly<{pitch:number; devicePitch:number}>;
export function exactLineGrid(measured:number, pitch:number, quantum:number):LineGrid|undefined {
  const count=Math.round(measured/pitch);
  if (!(count>0) || !Number.isFinite(count) || exactLineExtent(measured,pitch,quantum)!==count*pitch) return;
  return {pitch,devicePitch:measured/count};
}

export function fragmentRoom(room:number, grid?:LineGrid) {
  if (!grid || !(room>0)) return room;
  // Use the same tolerance as the final paragraph fit check. Never allow
  // a measurement probe to pay for another line with accumulated rounding.
  const lines=Math.floor((room+.05)/grid.pitch);
  if (!lines) return room;
  return lines*grid.devicePitch;
}

// Position within a section is not paragraph identity. Use a logical anchor
// for a unique paragraph. Repeated fragments remain tied to their flow slots.
export function reflowKeys(ids:readonly (string|undefined)[]) {
  const occurrences=new Map<string,number>();
  for (const id of ids) if(id) occurrences.set(id,(occurrences.get(id)??0)+1);
  return ids.map((id,index)=>id && occurrences.get(id)===1 ? 'anchor/'+id : 'slot/'+index);
}

export function paragraphPlacement(size:Size, band:Band, keepLines:boolean,
  following: (delta:number)=>Size | undefined) {
  const {capacity,fullHeight,offset,used,tallest,reserved,noteHeight,collapsed} = band;
  const canAdvance = used > 0 || offset > 0 || reserved > 0;
  let chain = size.height, after = size.after, relaxed: number | undefined;
  for (let delta = 1; ; delta++) {
    const item = following(delta);
    if (!item) break;
    chain += (item.tableStart ?? item.height) - Math.min(after,item.before);
    after = item.after;
    // A continuous section may have room on the next full page even
    // though its current band is short. Do not prematurely break a chain.
    if (chain + noteHeight > capacity && (!offset || chain + noteHeight > fullHeight)) {
      relaxed = chain + noteHeight;
      chain = size.height;
      break;
    }
  }
  const fits = (body:number, notes:number) => reserved + notes + Math.max(tallest,used + body) <= capacity + .05;
  const whole = fits(chain - collapsed, noteHeight);
  const keep = !whole && canAdvance && (chain > size.height || keepLines && size.height <= fullHeight);
  return {fits, whole, keep, canAdvance, chain, relaxed};
}

function intervals(pages:Iterable<number, void, void>) {
  const ranges: {first:number;last:number}[] = [];
  for (const page of [...pages].sort((a,b)=>a-b)) {
    const previous = ranges.at(-1);
    if (previous && previous.last+1 === page) previous.last = page;
    else ranges.push({first:page,last:page});
  }
  return ranges;
}

type Step = { input:string; advances:('page'|'column')[]; used:number; trailing:number };
// A cache without the current format version cannot prove that it stored
// every pagination dependency (notably continuation notes and numbering).
const cacheSchema = 2;
type Snapshot<Metrics> = { schema:number; environment:Record<string,string>; metrics:Map<string,{input:string;value:Metrics}>; flow:Map<string,Step> };

// Caches live for one desktop document view. Values are measurements and
// placement decisions, never DOM nodes, closures, document references or HTML.
// Reconstruct every displayed block from the new AST so event listeners and
// resource URLs cannot refer to a previous revision.
export type DocxPaginationCache<Metrics> = { last?:Snapshot<Metrics>; generation?:number };

export function startDocxReflow<Metrics>(owner:DocxPaginationCache<Metrics>, word:Fields, view:Fields) {
  const generation = owner.generation = (owner.generation ?? 0) + 1;
  const dirtyPages = new Set<number>();
  const reusedPages = new Set<number>();
  // schemaFamilies counts XML elements. Splitting a run changes these
  // diagnostics without changing any other paragraph's layout inputs.
  // The engine has resolved paragraph, character and table inheritance
  // into each block. Editing a style must not evict unrelated measurements.
  // Document defaults still influence blocks that lack explicit properties.
  const {blocks:_blocks,stories:_stories,outline:_outline,schemaFamilies:_schemaFamilies,
    styleSheet,styles:_styles,styleCompanions:_companions,...settings}=word;
  settings.styleDefaults=object(styleSheet).documentDefaults;
  // Block offsets are recomputed when the flow is sliced. Section identity
  // and all of its layout properties still participate in the environment.
  if (isList(settings.sections)) settings.sections=settings.sections.map(section=>{
    if (!isObject(section)) return section;
    const {startBlockIndex:_start,endBlockIndex:_end,...properties}=section;
    return properties;
  });
  const environment=Object.fromEntries(Object.entries({...settings,...view}).map(([k,v])=>[k,JSON.stringify(v)]));
  const last=owner.last?.schema===cacheSchema ? owner.last.environment : undefined;
  const invalidatedBy=last?[...new Set([...Object.keys(environment),...Object.keys(last)])].filter(k=>environment[k]!==last[k]):[];
  const reason=!owner.last?'cold':!last?'schema':invalidatedBy.length?'environment':'match';
  const previous=reason==='match'?owner.last:undefined;
  const current:Snapshot<Metrics>={schema:cacheSchema,environment,metrics:new Map<string, { input: string; value: Metrics; }>(),flow:new Map<string, Step>()};
  const rows={measured:0,reused:0,split:0};
  const measuredKeys:string[]=[];
  const dependencies:{source:string;start:string;length:number;page:number}[]=[];
  const stats={reason,rows,dependencies,measuredKeys,invalidatedBy,measured:0,reused:0,planned:0,restored:0,restoredRows:0,
    firstAffected:0,lastAffected:0,restoredAfter:0,splitFallbacks:0};
  const changed=(page:number)=>{
    dirtyPages.add(page);
    if (!stats.firstAffected || page < stats.firstAffected) stats.firstAffected=page;
    stats.lastAffected=Math.max(stats.lastAffected,page);
    stats.restoredAfter=0;
  };
  return {
    dependency(page:number,start:string,source:string,length:number) {
      changed(page);
      if (dependencies.length<64) dependencies.push({source,start,length,page});
    },
    rowCount(count:number,measured:boolean) {
      if (measured) rows.measured+=count;
      else rows.reused+=count;
    },
    splitRow() { rows.split++ },
    replan(page:number) { ++stats.planned; changed(page) },
    measure(key:string,input:string|undefined,read:()=>Metrics) {
      const cached=previous?.metrics.get(key);
      if (input && cached?.input===input) {
        current.metrics.set(key,cached);
        ++stats.reused;
        return cached.value;
      }
      const value=read();
      ++stats.measured;
      if (measuredKeys.length<128) measuredKeys.push(key);
      if (input) current.metrics.set(key,{input,value});
      return value;
    },
    lookup(key:string,input:string,page:number,row:boolean) {
      const step=previous?.flow.get(key);
      if (!step || step.input!==input) {
        ++stats.planned;
        changed(page);
        return;
      }
      current.flow.set(key,step);
      reusedPages.add(page);
      ++stats.restored;
      if(row) ++stats.restoredRows;
      if(stats.firstAffected) ++stats.restoredAfter;
      return step;
    },
    store(key:string,step:Step) { current.flow.set(key,step) },
    fallback() { ++stats.splitFallbacks },
    finish() {
      const published = owner.generation === generation;
      if (published) owner.last=current;
      return JSON.stringify({...stats, generation, published, affected:intervals(dirtyPages),
        restoredPages:intervals([...reusedPages].filter(page=>!dirtyPages.has(page)))});
    },
  };
}

export { docxCheckpointIdentity, saveDocxPageCheckpoint, resumeDocxPageCheckpoint,
  type DocxPageCheckpoint, type DocxPageCursor, type DocxRemainder, type DocxTableCursor } from './page-continuation.js';

type FloatBox = Readonly<{id:string;page:number;x:number;y:number;width:number;height:number}>;

function sameFloatBox(a:FloatBox,b:FloatBox|undefined) {
  return !!b && a.id===b.id && a.page===b.page && Math.abs(a.x-b.x)<.5 && Math.abs(a.y-b.y)<.5 &&
    Math.abs(a.width-b.width)<.5 && Math.abs(a.height-b.height)<.5;
}

export function sameDocxFloatPositions(previous:readonly FloatBox[], next:readonly FloatBox[]) {
  return previous.length===next.length && previous.every((item,i)=>sameFloatBox(item,next[i]));
}

// A wrap contour may advance its own anchor, disappear from that page and
// pull the anchor back. Break such a cycle before the device's pass limit.
// Pin only moving objects, using a measured position on the later page.
// Never accumulate probe nodes or make the chosen page an authored break.
export function docxFloatFeedback<T extends FloatBox>(history:readonly (readonly T[])[], next:readonly T[]) {
  const previous=history.at(-1);
  if(previous && sameDocxFloatPositions(previous,next))return {action:'stable'} as const;
  const start=history.findIndex(sample=>sameDocxFloatPositions(sample,next));
  if(start<0 && history.length<3)return {action:'continue'} as const;
  const states=history.slice(start<0 ? -1 : start);
  const measurements=states.map(frame=>new Map(frame.map(item=>[item.id,item])));
  const changed=new Set<string>();
  const pinned=next.map(item=>{
    let target=item;
    for(const prior of measurements) {
      const old=prior.get(item.id);
      if(!sameFloatBox(item,old))changed.add(item.id);
      if(old && old.page>target.page)target=old;
    }
    return target;
  });
  return {action:'pin',pinned,changed,reason:start<0?'float-anchor-limit':'float-anchor-cycle',
    period:start<0?0:history.length-start} as const;
}

// Partition the final intact paragraphs at a continuous section boundary.
// Every column supplies its own measured heights, including collapsed margins.
// At each trial height the latest reachable start minimizes the height of
// a given suffix. Do not assume a wider or narrower prior column can fit it.
export function balanceDocxColumns(columns:readonly (readonly {height:number;before:number;after:number}[])[],limit:number) {
  const n=columns[0]?.length??0;
  if(columns.length<2 || n<columns.length || columns.some(c=>c.length!==n))return;
  const metrics:((start:number,end:number)=>number)[]=[];
  for(const column of columns){
    const totals=[0],overlap:number[]=[];
    let prior=0, total=0;
    for(const item of column){
      const join=Math.min(prior,item.before);
      prior=item.after;
      if(!Number.isFinite(item.height)||item.height<item.before+item.after||item.before<0||item.after<0)return;
      total=total+item.height-join;
      totals.push(total);
      overlap.push(join);
    }
    metrics.push((start:number,end:number)=>{
      const first=totals[start], last=totals[end], collapsed=overlap[start];
      if(first===undefined || last===undefined || collapsed===undefined) return Infinity;
      return last-first+collapsed;
    });
  }
  function fit(capacity:number){
    const cuts:number[][]=[];
    for(const [i,height] of metrics.entries()){
      const cut:number[]=[];
      let start=-1;
      for(let end=i+1;end<=n;end++){
        if(i===0?end===1:cuts[i-1]?.[end-1]!==undefined)start=end-1;
        if(start>=0&&height(start,end)<=capacity)cut[end]=start;
      }
      cuts.push(cut);
    }
    if(cuts.at(-1)?.[n]===undefined)return;
    const result:{start:number;end:number;height:number}[]=[];
    let end=n;
    for(let i=columns.length-1;i>=0;i--){
      const start=cuts[i]?.[end], height=metrics[i];
      if(start===undefined || !height)return;
      result.push({start,end,height:height(start,end)});
      end=start;
    }
    return result.reverse();
  }
  let low=0,high=limit+.05;
  const initial=fit(high);
  if(!initial||!Number.isFinite(limit))return;
  let best=initial;
  // Finer than Chromium's subpixel layout unit.
  for(let step=0;step<48&&high-low>1/1024;step++){
    const mid=(low+high)/2,trial=fit(mid);
    if(trial){best=trial;high=mid}
    else low=mid;
  }
  return best;
}
