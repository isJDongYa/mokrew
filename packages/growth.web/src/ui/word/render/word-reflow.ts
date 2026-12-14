import type { WordTableGeometry } from './word-table-pagination.js';
import type { captureWordTabs } from './word-tabs.js';

type Fields = Record<string,unknown>;
type Metrics = { equationOverflow?:{available:number;required:number}; narrow?:{available:number;required:number}; height:number; before:number; after:number; rows:number[]; tabs:ReturnType<typeof captureWordTabs>;
  rowTabs:ReturnType<typeof captureWordTabs>[]; tableStart?:number; tableGeometry?:WordTableGeometry };
type Step = { input:string; advances:('page'|'column')[]; used:number; trailing:number };
type Snapshot = { environment:Record<string,string>; metrics:Map<string,{input:string;value:Metrics}>; flow:Map<string,Step> };

// Caches live for one desktop document view. Values are measurements and
// placement decisions, never DOM nodes, closures, document references or HTML.
// Reconstruct every displayed block from the new AST so event listeners and
// resource URLs cannot refer to a previous revision.
export type WordReflowCache = { last?:Snapshot };

export function startWordReflow(owner:WordReflowCache, word:Fields, view:Fields) {
  // schemaFamilies counts XML elements. Splitting a run changes these
  // diagnostics without changing any other paragraph's layout inputs.
  const {blocks:_blocks,stories:_stories,outline:_outline,schemaFamilies:_schemaFamilies,...settings}=word;
  const environment=Object.fromEntries(Object.entries({...settings,...view}).map(([k,v])=>[k,JSON.stringify(v)]));
  const last=owner.last?.environment;
  const invalidatedBy=last?[...new Set([...Object.keys(environment),...Object.keys(last)])].filter(k=>environment[k]!==last[k]):[];
  const reason=!owner.last?'cold':invalidatedBy.length?'environment':'match';
  const previous=reason==='match'?owner.last:undefined;
  const current:Snapshot={environment,metrics:new Map(),flow:new Map()};
  const stats={reason,invalidatedBy,measured:0,reused:0,planned:0,restored:0,restoredRows:0,
    firstAffected:0,lastAffected:0,restoredAfter:0,splitFallbacks:0};
  const changed=(page:number)=>{
    if (!stats.firstAffected) stats.firstAffected=page;
    stats.lastAffected=page;
    stats.restoredAfter=0;
  };
  return {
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
      ++stats.restored;
      if(row) ++stats.restoredRows;
      if(stats.firstAffected) ++stats.restoredAfter;
      return step;
    },
    store(key:string,step:Step) { current.flow.set(key,step) },
    fallback() { ++stats.splitFallbacks },
    finish() {
      owner.last=current;
      return JSON.stringify(stats);
    },
  };
}
export type WordReflowPass=ReturnType<typeof startWordReflow>;
