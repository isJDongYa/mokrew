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
import assert from 'node:assert/strict';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { buildId, documentCheck, installed, packageFile } from './document-check.mjs';
import { xlsxPart } from './xlsx-session.mjs';
import { sha } from './xlsx-function-roundtrip.mjs';
import { fixtureTree } from '../tests/tree-fixture.mjs';

const {create}=await installed('growth.document.xlsx/dist/format.js');
const {calculateTrial}=await xlsxPart('compatibility/calculationTrial.js');
const {fixtures,output:out}=documentCheck('xlsx','calculation-trials');
const build=buildId();
const sheet='workbook:sheet:1',id='trial';
const name='arch07-X417-73b932fb.xlsx';
const path=join(fixtures,name);
const src=read(path),original=sha(src);
const base=Object.freeze({product:'standard',version:'1',platform:'macos',language:'zh-CN',fonts:'local',purpose:'display'});
const compatibility=Object.freeze({...base,product:'desktop-sheets',version:'12.1.29182'});
const other=Object.freeze({...base,product:'local-example'});
const cells=['a1','B1','C1','D1','E1','F1','G1','H1'].map(cell=>({sheetId:sheet,cell}));
const formula=(cell,text)=>({kind:'sheet.setCell',cell,value:null,sheet,formula:{kind:'normal',text}});
const set=(cell,value)=>({kind:'sheet.setCell',cell,value,sheet});
const settings={kind:'document.batch',commands:[
  formula('D1','ERF.PRECISE(1)'),formula('E1','INDIRECT("R1C1")'),formula('F1','INDIRECT("A1",TRUE)'),
  formula('G1','SUM(A1:C1)'),formula('H1','D1+G1'),
]};
const independent=target=>target.product===other.product?{
  functions:name=>name==='SUM'?'unrecognized':undefined,
  indirect:'R1C1',cache:'report-error',
}:undefined;
const byCell=(result,ref)=>result.cells.find(q=>q.cell===ref);
const get=(result,ref)=>byCell(result,ref).value;

test('Trial calculation rebinds all formula and reference rules for the same immutable workbook',async()=>{
  const engine=create();
  const checks=[];
  async function open(bytes){
    await engine.open({name,id,path:join(out,name),bytes,history:[],cursor:0,cleanCursor:0});
    return engine.get(id).native;
  }
  const invoke=(target,signal)=>engine.project(id,{view:'workbook-calculation-trial',cells,target},signal);
  async function inspect(doc,label,amount){
    const root=doc.ast(),before=doc.state(),digest=sha(doc.serialize());
    const standard=await invoke(base);
    const observed=await invoke(compatibility);
    const fallback=await invoke({...compatibility,version:'unknown'});
    const simulated=calculateTrial(root,{target:other,cells},undefined,independent);
    const missing=calculateTrial(root,{target:base,cells},undefined,independent);
    const restored=await invoke(base);
    assert.deepEqual(standard,restored);
    assert.deepEqual(fallback.cells,standard.cells);
    assert.deepEqual(missing.cells,standard.cells);
    assert.deepEqual(standard.policy,missing.policy);
    assert.deepEqual(standard.policy,fallback.policy);
    assert.equal(byCell(standard,'D1').source,'evaluated');
    assert.ok(Math.abs(get(standard,'D1')-.8427007929497149)<1e-14);
    assert.equal(get(observed,'D1'),get(standard,'D1'));
    assert.equal(byCell(observed,'D1').source,'cached');
    assert.equal(byCell(observed,'D1').code,'#NAME?');
    assert.equal(get(standard,'E1'),'#REF!');
    assert.equal(get(observed,'E1'),'#REF!');
    assert.equal(get(simulated,'E1'),amount);
    assert.deepEqual(byCell(simulated,'E1').dependencies,[sheet+'!A1']);
    assert.deepEqual(byCell(standard,'E1').dependencies,[]);
    assert.equal(get(simulated,'G1'),'#NAME?');
    assert.equal(byCell(simulated,'G1').source,'unavailable');
    assert.equal(get(simulated,'D1'),get(standard,'D1'));
    for(const r of [standard,observed,fallback,simulated,missing,restored]){
      assert.equal(r.metrics.reusedBindings,false);
      assert.equal(r.metrics.parsedFormulas,7);
      assert.equal(byCell(r,'A1').source,'literal');
      assert.equal(get(r,'F1'),amount);
      assert.equal(get(r,'C1'),(amount+1)*2);
    }
    await assert.rejects(invoke(base,AbortSignal.abort()),{name:'AbortError'});
    await assert.rejects(invoke({...base,language:''}),TypeError);
    assert.deepEqual(doc.state(),before);
    assert.equal(doc.ast(),root);
    assert.equal(sha(doc.serialize()),digest);
    checks.push({label,amount,digest,before,standard,observed,simulated,restored});
  }
  let doc=await open(src);
  try{
    doc.apply(settings);
    await inspect(doc,'initial',417);
    doc.apply(set('A1',26));
    await inspect(doc,'edit',26);
    assert.ok(doc.undo());await inspect(doc,'undo',417);
    assert.ok(doc.redo());await inspect(doc,'redo',26);
    const output=join(out,name);
    write(output,doc.serialize());
    await engine.close(id);
    doc=await open(read(output));
    await inspect(doc,'cold',26);
    doc.apply(set('A1',4));
    await inspect(doc,'next',4);
    assert.equal(sha(read(path)),original);
    write(join(out,'trials.json'),JSON.stringify({build,name,original,output:sha(read(output)),checks},null,2));
  }finally{await engine.close(id);await engine.release()}
});

const {Soil}=await installed('soil/dist/index.js');
const {definition}=await installed('growth/dist/module.js');
const engineModule=await installed('growth.document.xlsx/dist/index.js');
const declaration=JSON.parse(read(packageFile('growth.document.xlsx/growth.json')));
const contract=declaration.provides.find(x=>x.id==='mokrew.document.calculate-xlsx');
const fixture=(id,options={})=>({id,version:'1.0.0',entry:'./fixture',environment:[],needs:[],provides:[],dependencies:[],optionalDependencies:[],...options});
test('Only an authorized consumer can evaluate a detached workbook, with no access to the surrounding document',async()=>{
  assert.deepEqual(contract.operations,['calculateWorkbook']);
  assert.deepEqual(declaration.dependencies,[]);
  let starting=true;
  const soil=new Soil(declaration.environment.filter(n=>!n.optional).map(({trait})=>({
    declaration:fixture('fixture.'+trait.id,{provides:[trait]}),
    open:()=>Object.fromEntries(trait.operations.map(operation=>[operation,()=>starting && operation==='existsSync'?false:assert.fail('Unexpected host access '+operation)])),
  })));
  const tree=fixtureTree({id:'workbook-trial',evidence:'workbook fixture',soil});
  // Register the installed composition without evaluating browser children.
  const loaded=[];
  tree.register(definition({
    declaration,
    load(entry) {
      assert.equal(entry,declaration.entry);
      loaded.push(entry);
      return engineModule;
    },
    readScript() { assert.fail('Calculation cannot request a browser resource') },
  },{version:declaration.version}));
  const client=allow=>tree.register({
    declaration:fixture('fixture.reader.'+allow,allow?{needs:[{trait:contract}]}:{}),
    start:wire=>wire.use(contract),
  });
  assert.throws(()=>tree.start(client(false)),/未声明/);
  assert.deepEqual(loaded,[]);
  const service=tree.start(client(true));
  assert.deepEqual(loaded,[declaration.entry]);
  starting=false;
  const originalFile='arch07-linked-240889f1e97c.xlsx';
  const bytes=read(join(fixtures,originalFile));
  const owner={revision:19,history:[],embedded:bytes};
  const before={revision:owner.revision,digest:sha(owner.embedded),history:owner.history.length};
  const refs=['A1','D1','E1','F1','I1'].map(cell=>({sheetId:sheet,cell}));
  const source=()=>({target:base,bytes:owner.embedded,cells:refs});
  const events=[];
  try{
    const control=await service.calculateWorkbook(source());
    assert.equal(get(control,'D1'),9);
    assert.equal(get(control,'F1'),6);
    assert.equal(get(control,'I1'),74);
    assert.equal(byCell(control,'I1').source,'cached');
    assert.equal(byCell(control,'I1').code,'#NAME?');
    events.push({phase:'control',control});
    const sending={...source(),bytes:Buffer.from(owner.embedded),cells:structuredClone(refs)};
    const detached=service.calculateWorkbook(sending);
    sending.bytes.fill(0);
    sending.cells[0].cell='M15';
    assert.deepEqual(await detached,control);
    events.push({phase:'independent'});
    await assert.rejects(service.calculateWorkbook(source(),AbortSignal.abort()),{name:'AbortError'});
    const controller=new AbortController();
    const pending=service.calculateWorkbook(source(),controller.signal);
    controller.abort();
    await assert.rejects(pending,{name:'AbortError'});
    events.push({phase:'aborted-before-and-after-submission'});
    await assert.rejects(service.calculateWorkbook({...source(),bytes:undefined,path}),TypeError);
    await assert.rejects(service.calculateWorkbook({...source(),cells:[{sheetId:sheet,cell:'A1048577'}]}),RangeError);
    await assert.rejects(service.calculateWorkbook({...source(),cells:[{sheetId:'unreadable',cell:'D1'}]}));
    const next=await service.calculateWorkbook(source());
    assert.deepEqual(next,control);
    const after={revision:owner.revision,digest:sha(owner.embedded),history:owner.history.length};
    assert.deepEqual(before,after);
    events.push({phase:'recovered',after});
    write(join(out,'embedded.json'),JSON.stringify({build,name:originalFile,original:before.digest,before,events},null,2));
  }finally{await tree.close()}
  assert.deepEqual(loaded,[declaration.entry]);
  assert.ok(tree.seed.facts().length>0 && tree.seed.facts().every(f=>f.revoked));
});
