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
type Query=Record<string,unknown>;
type Change={
  changedParts?:readonly string[];changedNodeIds?:readonly string[];
  referenceChanges?:readonly unknown[];imports?:readonly unknown[];
};
type Publication={
  generation:number;direction:string;nodes:string[];parts:string[];
  referenceCount:number;importCount:number;requiresSnapshot:boolean;
};

// Keep IDs, never cell values or AST snapshots. Publication generations are
// monotone, unlike the undo cursor. A gap is a request for a fresh read.
export function changeLog(){
  const rows:Publication[]=[];
  let bytes=0;
  return {
    append(generation:number,direction:string,change:Change){
      const nodes=change.changedNodeIds??[],parts=change.changedParts??[];
      const row:Publication={generation,direction,nodes:nodes.slice(0,128),parts:parts.slice(0,64),
        referenceCount:change.referenceChanges?.length??0,importCount:change.imports?.length??0,
        requiresSnapshot:!nodes.length||nodes.length>128||parts.length>64||!!change.referenceChanges?.length};
      rows.push(row);
      bytes+=Buffer.byteLength(JSON.stringify(row));
      while(rows.length>512||bytes>2*1024*1024)bytes-=Buffer.byteLength(JSON.stringify(rows.shift()));
    },
    read({scope,since=0,offset=0,limit=32,...rest}:Query,generation:number){
      if(Object.keys(rest).length||typeof since!=='number'||!Number.isSafeInteger(since)||since<0||since>generation||
        typeof offset!=='number'||!Number.isSafeInteger(offset)||offset<0||
        typeof limit!=='number'||!Number.isSafeInteger(limit)||limit<1||limit>100)throw new RangeError('Invalid change log request');
      const earliest=(rows[0]?.generation??generation+1)-1;
      if(since<earliest)return {scope,generation,earliest,gap:true,requiresSnapshot:true,items:[]};
      const available=rows.filter(row=>row.generation>since);
      if(offset>available.length)throw new RangeError('Invalid change log offset');
      const items=structuredClone(available.slice(offset,offset+limit));
      return {scope,generation,earliest,gap:false,items,offset,total:available.length,
        requiresSnapshot:available.some(row=>row.requiresSnapshot),
        ...(offset+limit<available.length&&{nextOffset:offset+limit})};
    },
    clear(){rows.length=bytes=0;}
  };
}

type SolverReport=import('../spreadsheet/calculationTypes.js').SolverReport;
type Execution={solverReports?:ReadonlyMap<string,SolverReport>;order:readonly string[];targets:readonly string[];unavailable:readonly string[];
  metrics:{reusedBindings?:boolean;evaluatedFormulas:number}};
type Selection={automatic?:boolean;references?:readonly import('../spreadsheet/calculationTypes.js').Address[];sheetId?:string};
type State={diagnostic?:SolverReport;solver?:SolverReport;execution:string;reason:string;pass:number};
// Transaction-local until commit. Do not let preflight or failed drafts publish
// diagnostics. Equal cached values do not require dirtying a package part.
export function createCalculationRecord(){
  let pass=0,executions=0,truncated=false;
  const records=new Map<string,State>();
  return {
    get ran(){return pass>0;},
    record(result:Execution,selection:Selection){
      pass++;
      executions+=result.metrics.evaluatedFormulas;
      const reason=selection.references?'precedent-change':selection.sheetId?'sheet':
        selection.automatic?'automatic':'explicit';
      function put(key:string,execution:string){
        if(records.size>=65536&&!records.has(key)){truncated=true;return;}
        const solver=result.solverReports?.get(key);
        const diagnostic=solver?.name==='FIELDVALUE'||solver?.name==='FILTERXML';
        records.set(key,{execution,reason,pass,...(diagnostic?{diagnostic:solver}:solver?{solver}:{})});
      }
      for(const key of result.targets)put(key,'targeted');
      for(const key of result.order)put(key,'evaluated');
      for(const key of result.unavailable)put(key,'unavailable');
    },
    finish(generation:number,evaluationEpoch:number){
      return {summary:{generation,evaluationEpoch,passes:pass,executions,truncated},
        entry:(key:string)=>({...records.get(key)??{execution:truncated?'unverified':'not-targeted'}})};
    },
  };
}
