// Compare two independent test trees. This script never loads either runtime.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
const [prior,current]=process.argv.slice(2).map(d=>resolve(d));
assert.ok(prior&&current&&prior!==current,'Choose distinct reference and candidate replay directories');
const read=(root,name)=>JSON.parse(readFileSync(join(root,name),'utf8'));
function report(root){
  const summary=read(root,'summary.json');
  assert.equal(summary.profile,'replay');
  assert.deepEqual(summary.problems,[]);
  const rows=read(root,'results.json');
  assert.ok(rows.length && rows.every(row=>row.ok));
  const traces=new Map();
  for(const row of rows){
    const key=JSON.stringify([row.sample,row.test,row.commands]);
    const match={changed:row.changed,parts:row.diff,semantic:row.states.find(s=>s.step==='cold').semantic,
      relations:row.states.find(s=>s.step==='cold').relations,source:row.sourceHash};
    const list=traces.get(key)??[];
    list.push(match);traces.set(key,list);
  }
  return {operations:summary.operations,traces};
}
const old=report(prior),next=report(current);
const catalog=read(current,'command-catalog/artifacts/commands.json');
const families=new Map();
for(const {kind,family,route} of catalog){
  if(!['command','comparison-only','internal','batch'].includes(route))continue;
  const group=families.get(family)??{counts:[],pairs:[]};
  families.set(family,group);
  const count=op=>({changes:op?.changed??0,native:op?.native??0});
  group.counts.push({kind,route,previous:count(old.operations[kind]),current:count(next.operations[kind])});
  for(const [key,entries] of next.traces){
    const [sample,suite,ops]=JSON.parse(key);
    // Batch rows retain their ordered public members, not the envelope.
    if(route==='batch'?ops.length<2:!ops.includes(kind))continue;
    const before=old.traces.get(key)??[];
    for(const after of entries){
      const ref=before.find(o=>o.source===after.source)??before[0];
      const difference=!ref?'new-case':ref.source!==after.source?'different-input':ref.semantic!==after.semantic?'projection':
        ref.relations!==after.relations?'relations':'same';
      group.pairs.push({kind,sample,suite,ref,after,difference});
    }
  }
}
const notes=[];
for(const [family,{counts,pairs}] of families){
  const native=counts.reduce((n,item)=>n+item.current.native,0);
  const common=pairs.filter(pair=>pair.ref).length;
  const batches=counts.some(item=>item.route==='batch')?pairs.length:0;
  notes.push({family,native,batches,common,identical:pairs.filter(p=>p.difference==='same').length,changes:pairs.filter(p=>p.difference==='projection'||p.difference==='relations').length});
}
writeFileSync(join(current,'family-comparison.json'),JSON.stringify({notes,families:Object.fromEntries(families)},null,2)+'\n');
console.table(notes);
assert.ok(notes.every(n=>n.common>0),'Missing an independent prior result for a command family');
