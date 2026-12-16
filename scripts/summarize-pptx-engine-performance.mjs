// node scripts/summarize-pptx-engine-performance.mjs OUT ENGINE PROBES SERVICE CHART CHART_PROBES ARCHIVE_PROBES [STRUCTURE]
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { gzipSync } from 'node:zlib';
const [out,...folders]=process.argv.slice(2);
assert.ok(folders.length===6||folders.length===7);
const [engine,probe,service,chart,chartProbe,archiveProbe,structure]=folders.map(path=>JSON.parse(readFileSync(join(path,'summary.json'),'utf8')));
const raw={engine,probe,service,chart,chartProbe,archiveProbe,...(structure?{structure}:{})};
const summary={};
function distribution(values){
  const sorted=[...values].sort((a,b)=>a-b);
  const median=items=>(items[Math.floor((items.length-1)/2)]+items[Math.floor(items.length/2)])/2;
  const p50=median(sorted);
  return {n:sorted.length,p50,min:sorted[0],max:sorted.at(-1),mad:median(sorted.map(x=>Math.abs(x-p50)).sort((a,b)=>a-b))};
}
const sources=new Map(),fingerprints=new Map();
for(const [kind,suite] of Object.entries(raw)){
  const saved=kind==='service';
  const versions=suite.runtime?.builds??suite.builds;
  const byInput={};
  summary[kind]={builds:versions,inputs:byInput};
  for(const result of suite.runs){
    const {id,key,index,status}=result;
    const row=result.row??result;
    const digest=row.sha256??result.digest;
    assert.ok(digest);
    assert.equal(digest,sources.get(id)??digest);sources.set(id,digest);
    const input=byInput[id]??={sha256:digest};
    const info=input[key]??={attempts:0,failed:[],measures:{},artifacts:0};
    info.attempts++;
    if(status!==0){
      assert.ok(['P137','P138'].includes(id)&&key==='A'&&kind!=='chart');
      const reason=row.error?.split('\n')[0];assert.match(reason,/Cannot update a workbook shared/);
      info.failed.push({index,status,reason,elapsed:row.elapsed,peak:row.peak});
      continue;
    }
    assert.ok(!result.error,result.error);
    assert.equal(row.success??row.passed,true);
    const add=(name,value)=>{
      assert.ok(Number.isFinite(value));
      const series=info.measures[name]??=[];
      series.push({value,index});
    };
    if(saved){
      for(const e of row.events){
        add(e.label,e.reply-e.request);add(e.label+'.rss',e.peak);
        for(const phase of new Set(e.stages.map(x=>x.name))){
          const ms=e.stages.filter(x=>x.name===phase).reduce((total,x)=>total+x.end-x.at,0);
          add(e.label+'.'+phase,ms);
        }
        if(e.label==='external-while-clean')assert.ok(e.code);
        if(e.label==='already-clean'&&key==='B')assert.ok(!e.stages.some(x=>x.name==='serializePackage'));
      }
      assert.ok(row.files.every(file=>file.resources===row.files[0].resources&&file.rels===row.files[0].rels));
      for(const round of row.rounds)add('reopen.'+round.i,round.ms);
      info.artifacts+=row.files.length;
    }else{
      const events=row.events;
      add('peakRss',row.peak);add('elapsed',row.elapsed);
      for(const e of events)add(e.name,e.ms);
      const end=name=>events.find(e=>e.name===name);
      if(end('open')){
        for(const name of ['overview','slide','preflight'])add('fromOpen.'+name,end(name).start+end(name).ms-end('open').start);
        add('bytesPerSecond',row.bytes*1000/end('read').ms);
        assert.ok(row.model.slides>0);
        if(kind==='structure'){
          const model=row.model,parts=row.stages.open;
          assert.deepEqual(input.model??=model,model);
          assert.equal(parts['parsePptxPresentationAst/init.slideIdsByPart'].items,model.slides);
          for(const [name,count] of [['mastersByPart',model.masters],['layoutsByPart',model.layouts],
            ['themes',model.themes],['slides',model.slides]]){
            assert.equal(parts['parsePptxPresentationModel/init.'+name].items,count);
          }
          assert.equal(parts['init.slides/parseSlide'].count,model.slides);
          const validate=Object.entries(parts).filter(([name])=>name.endsWith('/validateLocalDrawingReferences'));
          assert.equal(validate.reduce((s,[,step])=>s+step.count,0),model.slides);
          if(key==='B')assert.equal(parts['validateLocalDrawingReferences/parseOoxmlXml'],undefined);
          assert.equal(parts['parsePptxPresentationAst/init.slides'].items,model.slides);
        }else if(id==='P085'){assert.equal(row.container.logical,39);assert.equal(row.container.physical,40);}
      }
      for(const item of row.saves){
        const signature=id+'-'+item.type;
        assert.equal(item.logicalHash,fingerprints.get(signature)??item.logicalHash);
        fingerprints.set(signature,item.logicalHash);
        assert.equal(item.compiled.revision,item.revision);
        assert.deepEqual([...item.compiled.changedParts].sort(),item.changed);
        if(item.mode==='incremental')assert.equal(item.parts,item.compiled.reusedCount+item.compiled.regeneratedCount);
        if(kind==='archiveProbe'&&item.mode==='incremental'){
          const stages=row.stages[item.type+'.incremental.serialize'];
          const zip=key=>stages['writeOoxmlArchiveReusingParts/'+key];
          assert.equal(zip('copyCompressed').count,item.parts-1);
          assert.equal(zip('compress').count,1);
          assert.equal(zip('compress').bytes,item.changedBytes);
          assert.equal(zip('readOoxmlArchive').decodedBytes,row.container.uncompressed);
          const checks=Object.entries(stages).filter(([name])=>name.endsWith('/validateLocalDrawingReferences'));
          assert.equal(checks.length,1);
          const verified=checks[0][1];
          assert.equal(verified.count,row.model.slides);
          assert.equal(Object.keys(verified.parts).length,row.model.slides);
          assert.equal(verified.parts[row.model.first],item.changedBytes);
        }
        if(kind==='chartProbe'){
          const detail=row.stages['shared.'+item.mode+'.serialize'];
          assert.equal(row.stages.open['parseChartWorkbookAst/readOoxmlArchive'].count,1);
          assert.equal(detail['writeChartWorkbook/readOoxmlArchive'].count,1);
          assert.equal(detail['writeChartWorkbook/writeOoxmlArchive'].count,1);
          assert.equal(detail['applyPptxChartDataEdit/serializeOoxmlXml'].count,id==='P137'?1:2);
        }
        info.artifacts++;
      }
    }
  }
  for(const row of Object.values(byInput))for(const k of ['A','B']){
    const info=row[k];assert.equal(info.attempts,['probe','archiveProbe','structure'].includes(kind)?1:4);
    for(const [field,values] of Object.entries(info.measures)){
      const slowestIndex=values.reduce((x,y)=>x.value>y.value?x:y).index;
      info.measures[field]={...distribution(values.map(x=>x.value)),slowestIndex};
    }
  }
}
mkdirSync(resolve(out),{recursive:true});
writeFileSync(join(out,'perf-engine-raw.json.gz'),gzipSync(JSON.stringify(raw,(key,value)=>
  typeof value==='string'?value.replace(/file:\/\/\/[^\n ]+\/node_modules\/@mokrew\//gu,'@mokrew/'):value)));
writeFileSync(join(out,'perf-engine-summary.json'),JSON.stringify({summary,parts:Object.fromEntries(fingerprints)},null,2)+'\n');
console.log('Checked',sources.size,'input hashes,',fingerprints.size,'edit fingerprints and all diagnostic counters');
