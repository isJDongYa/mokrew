// Reusable regression gate. Only read evidence explicitly supplied by the
// caller. A missing measurement or a failed correctness check is a failure.
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
import {xlsxCommands} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/contract.js';
import {xlsxFunctionInventory} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js';

if(!process.argv[2])throw Error('Provide the XLSX acceptance directory');
const dir=resolve(process.argv[2]);
const read=file=>readFileSync(join(dir,file),'utf8');
const lines=file=>read(file).trim().split(/\r?\n/u);
const trace=lines('transactions.tsv').map(line=>line.split('\t'));
const changed=new Set(trace.filter(row=>['domain','source','transaction'].includes(row[2]) && row[3]==='change').map(r=>r[1]));
const service=new Set(trace.filter(row=>row[2]==='service').map(row=>row[1]));
const fn=new Set(trace.filter(row=>row[2]==='function').map(row=>row[1]));
assert.equal(trace.filter(r=>r[3]==='forbidden'||r[3]==='bytes').length,0);
for(const item of xlsxCommands)assert.ok((item.headless?changed:service).has(item.kind),item.kind);
for(const kind of changed)assert.ok(xlsxCommands.some(c=>c.kind===kind&&c.headless),kind);
for(const item of xlsxFunctionInventory)assert.equal(item.observedResult,fn.has(item.name),item.name);
for(const name of fn)assert.ok(xlsxFunctionInventory.some(item=>item.name===name),name);
const records=lines('回归索引.tsv').slice(1);
let tests=0;
for(const row of records){
  const [, ,count,status,file,sha]=row.split('\t');
  assert.equal(status,'通过');
  assert.equal(createHash('sha256').update(read(file)).digest('hex'),sha,file);
  tests+=Number(count)||0;
}
assert.ok(records.length>=87 && tests>=754);
const interop=lines('WPS实机往返.tsv').slice(1);
assert.equal(interop.length,106);
for(const line of interop)assert.equal(line.split('\t').at(-2),'是');
console.log(JSON.stringify({tests,scripts:records.length,commands:changed.size,service:service.size,functions:fn.size,wps:interop.length}));
const load=(code,i=1)=>JSON.parse(read(code+'-'+i+'.json'));
function validateHot(sample){
  assert.equal(sample.ok,true);
  const large=sample.scenario==='S2';
  assert.equal(sample.hotCalculation.evaluatedFormulas,1);
  assert.equal(sample.hotCalculation.indexedCells,10);
  assert.equal(sample.hotCalculation.parsedFormulas,1);
  assert.equal(sample.writes.runs.length,30);
  assert.equal(sample.reads.runs.length,30);
  assert.ok(sample.first100<=(large?5000:1000),'first window');
  assert.ok(sample.writes.p95<=(large?100:50),'hot write');
  assert.ok(sample.reads.p95<=(large?50:30),'hot read');
  assert.ok(sample.compile+sample.write<=(large?10000:2000),'file write');
  assert.deepEqual(sample.parts,['xl/worksheets/sheet1.xml']);
  assert.ok(sample.scanned>0 && sample.scanned<65537);
  if(large)assert.ok(sample.completeRebuild>0);
}
for(const code of ['S1','S2']){
  const first=load(code);
  for(let i=1;i<=5;i++){
    const sample=load(code,i);
    assert.equal(sample.sha256,first.sha256);
    validateHot(sample);
  }
  const fault={...first,hotCalculation:{...first.hotCalculation,indexedCells:first.n*first.w}};
  assert.throws(()=>validateHot(fault),assert.AssertionError);
  console.log(code,'5 independent opens and 150 measured edits passed. Injected full scan rejected.');
}
for(const code of ['S3a','S3b','S4a','S4b','S7','S7text','S7grid','S8']){
  const item=load(code);
  assert.ok(item.ok && item.reopen>0 && item.compile>0 && item.peakKiB>0);
  if(code.startsWith('S3'))assert.equal(item.sum,item.n*(item.n+1)/2);
  if(code==='S4b')assert.equal(item.parts.length,2);
  if(code.startsWith('S7'))assert.ok(item.bytes>90_000_000 && item.bytes<140_000_000);
  if(code==='S8'){
    assert.ok(item.sort>0 && item.filter>0 && item.insert>0 && item.thousandChangesAndUndos>0);
    assert.equal(item.operations.length,5);
    for (const operation of item.operations) {
      assert.ok(operation.history>0 && operation.nodes>0 && operation.ms>0 && operation.evaluated>=0);
    }
    assert.equal(item.cancel.bytes,0);
    assert.equal(item.cycles.length,6);
    assert.deepEqual(item.cycles.at(-1).resources,item.cycles[0].resources);
    assert.ok(item.cycles.at(-1).heap < item.cycles[0].heap + 8*1024*1024);
  }
  console.log(code,'verified',item.sha256);
}
const comparisons=lines('三入口对照.jsonl').map(JSON.parse);
const replayed=new Set();
for(const row of comparisons){
  assert.ok(row.passed && row.session.hash, row.kinds.join(','));
  assert.equal(row.branches.permission,'denied');
  assert.equal(row.branches.invalid,'rejected');
  assert.equal(row.branches.stale,'rejected');
  assert.ok(row.branches.repeated);
  assert.deepEqual(row.session,row.human);
  assert.deepEqual(row.session,row.agent);
  for(const name of row.kinds) replayed.add(name);
}
for(const item of xlsxCommands.filter(c=>c.agent && c.headless))assert.ok(replayed.has(item.kind),'missing replay '+item.kind);
console.log('Three entry points',comparisons.length,'runs',replayed.size,'commands.');
for(const row of lines('三入口对照.jsonl.tsv')){
  const [,name,count]=row.split('\t');
  const signature=xlsxFunctionInventory.find(item=>item.name===name);
  assert.ok(signature && signature.minimumArguments <= Number(count) && signature.maximumArguments >= Number(count),name+' '+count);
}
const functions=lines('WPS函数逐格.tsv').slice(1).map(line=>line.split('\t'));
assert.deepEqual(functions.map(row=>row[0]),xlsxFunctionInventory.filter(fn=>fn.support==='recalculate').map(fn=>fn.name));
const differences=functions.filter(row=>row[6]==='否');
assert.deepEqual(differences.map(row=>row[0]),JSON.parse(read('函数复算.json')).delta.map(row=>row[0]));
console.log('WPS independent recalculations',functions.length,'different',differences.length);
const outputs=lines('编译对照.jsonl').map(JSON.parse);
const audited=new Set();
for(const record of outputs){
  assert.deepEqual(record.unplanned,[],record.kinds.join(','));
  assert.equal(record.ast,record.incremental,record.kinds.join(','));
  assert.equal(record.incremental,record.full,record.kinds.join(','));
  for(const kind of record.kinds)audited.add(kind);
}
for(const name of changed)assert.ok(audited.has(name),'missing differential '+name);
console.log('Compiled and reopened',outputs.length,'examples covering',audited.size,'commands.');

// A product hand-off must include actual inputs and the independently saved
// results. Do not treat an untouched copy as an interoperability round trip.
const reverse=JSON.parse(read('反向往返.json'));
for(const [name,hash] of Object.entries(reverse.sha256)){
  assert.ok(['WPS-本机回归原件.xlsx','Mokrew-本机回归补录.xlsx','WPS-本机回归复核.xlsx'].includes(name));
  assert.equal(createHash('sha256').update(readFileSync(join(dir,name))).digest('hex'),hash,name);
}
assert.equal(new Set(Object.values(reverse.sha256)).size,3);
assert.equal(reverse.original.total,54);
assert.equal(reverse.appended.total,93);
assert.deepEqual(reverse.saved.rows,reverse.appended.rows);
assert.equal(reverse.saved.total,93);
assert.deepEqual(reverse.saved.formulas,reverse.original.formulas);
const drawings=JSON.parse(read('对象往返.json'));
assert.equal(drawings.original.marker,9);
assert.equal(drawings.returned.marker,17);
assert.deepEqual(drawings.reopened.sheets,drawings.returned.sheets);
assert.equal(drawings.returned.sheets[0].objects[0].resource,drawings.original.sheets[0].objects[0].resource);
const inventory=JSON.parse(read('本机样本读取.json'));
assert.ok(inventory.filter(f=>f.status==='opened').length>=155);
assert.deepEqual(inventory.filter(f=>f.status==='rejected').map(f=>f.name).sort(),
  ['xlsx-37-agile-intake-vault.xlsx','xlsx-37-standard-intake-vault.xlsx']);
console.log('Local fixture files',inventory.length,'WPS native return',reverse.saved.total,'WPS drawing sheets',drawings.reopened.sheets.length);
