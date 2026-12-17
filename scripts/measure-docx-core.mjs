// MOKREW_TEST1_DIR=... node --expose-gc scripts/measure-docx-core.mjs [baseline.json]
// Optional budgets: MOKREW_DOCX_P95_LIMIT_MS, MOKREW_DOCX_MAX_P95_RATIO.
import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdtempSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { arch, cpus, homedir, platform, release, totalmem } from 'node:os';
import { join, resolve } from 'node:path';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readDocxAgentView as query } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/agentView.js';

const root=fileURLToPath(new URL('../',import.meta.url));
const area=join(root,'tmp/docx-core');
mkdirSync(area,{recursive:true});
const out=mkdtempSync(join(area,'performance-'));
const report=join(out,'measurements.json');
console.log(report);
if(!process.env.MOKREW_TEST1_DIR)throw new Error('Set MOKREW_TEST1_DIR');
const input=join(resolve(process.env.MOKREW_TEST1_DIR),'__echoink_document_fixtures__','docx');
const hash=data=>createHash('sha256').update(data).digest('hex');
const files=path=>readdirSync(path,{recursive:true}).sort();
const fonts=['/System/Library/Fonts','/Library/Fonts',join(homedir(),'Library/Fonts')].filter(existsSync);
const fontFiles=fonts.flatMap(folder=>files(folder).filter(n=>/\.(?:ttf|otf|ttc|dfont)$/iu.test(n)).map(n=>[n,statSync(join(folder,n)).size]));
const engine=join(root,'dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime');
const buildHash=hash(JSON.stringify(files(engine).filter(f=>f.endsWith('.js')).map(f=>[f,hash(readFileSync(join(engine,f)))])));
const machine={platform:platform(),version:release(),arch:arch(),node:process.version,processor:cpus()[0].model,
  processors:cpus().length,memory:totalmem(),fontInventory:hash(JSON.stringify(fontFiles)),fontCount:fontFiles.length,gc:!!global.gc};
const baseline=process.argv[2]&&JSON.parse(readFileSync(process.argv[2]));
if(baseline)assert.deepEqual(machine,baseline.machine,'Performance comparison needs an identical runtime and font inventory');
function setting(key){
  const value=process.env[key];
  if(value===undefined)return null;
  if(!Number.isFinite(+value)||Number(value)<=0)throw new TypeError(key+' must be positive');
  return +value;
}
const absolute=setting('MOKREW_DOCX_P95_LIMIT_MS'),relative=setting('MOKREW_DOCX_MAX_P95_RATIO');
if(relative&&!baseline)throw new Error('The relative budget needs a baseline');
let counters={};
const trace=({stage})=>{counters[stage]=(counters[stage]??0)+1};
const events=channel('mokrew.docx.engine');
const samples=[],violations=[];
const measure=(phase,run)=>{
  const memory=process.memoryUsage(), start=performance.now();
  counters={};
  const value=run();
  const ms=performance.now()-start;
  const peakKiB=process.resourceUsage().maxRSS;
  const after=process.memoryUsage();
  samples.push({phase,ms,peakKiB,rss:after.rss,heapDelta:after.heapUsed-memory.heapUsed,externalDelta:after.external-memory.external,counters});
  return value;
};
const results=[];
for(const id of ['08','03','23','32']){
  const name=readdirSync(input).find(n=>n.startsWith('docx-'+id+'-')&&n.endsWith('.docx'));
  const source=join(input,name),copy=join(out,name);
  cpSync(source,copy);
  const data=readFileSync(copy);
  const sourceHash=hash(data),prior=baseline?.results.find(item=>item.name===name);
  if(prior)assert.equal(prior.sourceHash,sourceHash);
  global.gc?.();
  const start=samples.length;
  events.subscribe(trace);
  const s=measure('open',()=>open(name,data));
  const original=s.ast();
  const rows={count:0},paragraphs=[];
  const visit=blocks=>{
    for(const block of blocks){
      if(block.type==='paragraph')paragraphs.push(block);
      for(const row of block.rows??[]){rows.count++;for(const cell of row.cells)visit(cell.blocks)}
    }
  };
  visit(original.word.blocks);
  const candidates=paragraphs.filter(p=>p.text.length>4 && p.outlineLevel===undefined &&
    p.runs.every(r=>!r.image&&!r.noteReference&&!r.fieldId&&!r.href&&!r.revision));
  const targets=[candidates[0],candidates[Math.floor(candidates.length/2)],candidates.at(-1)];
  const read=paragraphId=>query(s.ast(),{scope:'paragraph',id:paragraphId}).word;
  const stats={name,sourceHash,paragraphs:paragraphs.length,rows:rows.count,documentBytes:data.length,
    resources:original.resourcePaths.length,targets:targets.map(p=>p.id)};
  measure('passthrough',()=>assert.equal(hash(s.serialize()),sourceHash));
  measure('index',()=>read(targets[1].id));
  for(let i=0;i<12;i++)measure('lookup',()=>read(targets[i%3].id));
  const expected=new Map(targets.map(p=>[p.id,p.text]));
  for(let i=0;i<63;i++){
    const p=targets[i%3];
    const command={kind:'word.editTextSelection',paragraphId:p.id,startOffset:1,endOffset:1,text:'测'};
    const priorAst=s.ast();
    measure(i<3?'first':'edit',()=>s.apply(command,{expectedRevision:i}));
    const shared=priorAst.word.blocks.filter((block,index)=>s.ast().word.blocks[index]===block).length;
    const sample=samples.at(-1);
    sample.changedBlocks=priorAst.word.blocks.length-shared;
    if(sample.counters['project-paragraph'])assert.equal(sample.changedBlocks,1);
    for(const forbidden of ['parse-input','read-xml','encode-xml','compile-parts','compile-archive'])assert.ok(!sample.counters[forbidden]);
    expected.set(p.id,expected.get(p.id).slice(0,1)+'测'+expected.get(p.id).slice(1));
  }
  for(const [paragraphId,text] of expected)assert.equal(read(paragraphId).text,text);
  const saved=measure('save',()=>s.save());
  const again=measure('reopen',()=>open(name,saved));
  for(const [paragraphId,text] of expected)assert.equal(query(again.ast(),{scope:'paragraph',id:paragraphId}).word.text,text);
  events.unsubscribe(trace);
  // Query the corpus dimensions only after timing to avoid warming the media cache.
  const images=original.resourcePaths.filter(path=>/(?:^|\/)media\//i.test(path));
  stats.imageBytes=images.reduce((n,path)=>n+again.readPart(path).length,0);
  stats.fonts=[...new Set(paragraphs.flatMap(p=>p.runs.flatMap(r=>[
    r.fontFamily,r.asciiFont,r.highAnsiFont,r.eastAsiaFont,r.complexScriptFont]).filter(s=>typeof s==='string')))].sort();
  s.close();again.close();
  assert.equal(hash(readFileSync(source)),sourceHash);
  const raw=samples.slice(start);
  const phases={};
  for(const phase of new Set(raw.map(x=>x.phase))){
    const timings=raw.filter(x=>x.phase===phase).sort((a,b)=>a.ms-b.ms);
    const quantile=q=>timings[Math.ceil(q*timings.length)-1].ms;
    const p95=quantile(.95);
    const reference=prior?.phases[phase]?.p95;
    const ratio=reference?p95/reference:null;
    const issue=phase==='edit'&&((absolute&&p95>absolute)||(relative&&ratio&&ratio>relative));
    if(issue)violations.push({name,phase,p95,ratio,worst:timings.at(-1)});
    phases[phase]={count:timings.length,p50:quantile(.50),p95,ratio,peakKiB:Math.max(...timings.map(x=>x.peakKiB))};
  }
  console.log(id,'edit p95',phases.edit.p95.toFixed(3),'ratio',phases.edit.ratio?.toFixed(2)??'unmeasured');
  results.push({...stats,phases,raw,outputHash:hash(saved)});
}
writeFileSync(report,JSON.stringify({machine,buildHash,baseline:baseline?.buildHash??null,
  scope:'Local engine, milliseconds, first open per fixture, process maxRSS high-water mark in KiB, no display timing',
  budget:{absolute,relative},results,violations},null,2));
if(violations.length)process.exitCode=1;
