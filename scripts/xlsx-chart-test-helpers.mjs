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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {after} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync,mkdtempSync,rmSync,realpathSync} from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {spawnSync} from 'node:child_process';
import {strFromU8,unzipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const fixtures=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
const editions=[process.env.MOKREW_XLSX_SCHEMA_ROOT,process.env.MOKREW_XLSX_2026_SCHEMA_ROOT];
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const record={inputs:{},checks:[]};
const sample=name=>{
  const bytes=readFileSync(join(fixtures,name));record.inputs[name]=digest(bytes);
  return bytes;
};
const first='workbook:sheet:1',second='workbook:sheet:2',file='source.xlsx',options={preview:false};
const drawing=(s,id=first)=>s.ast().worksheets.get(id).drawings.find(d=>d.kind==='chart');
const chart=(s,id=first)=>drawing(s,id).chart;
const series=(s,id=first)=>chart(s,id).plots[0].series[0];
const query=(s,id=first)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId:id,query:drawing(s,id).id}}).xlsx;
const set=(cell,value,sheet=second)=>({kind:'sheet.setCell',sheet,cell,value});
const command=(s,kind,parameters={},sheetId=first)=>({kind:'sheet.'+kind,sheetId,drawingId:drawing(s,sheetId).id,...parameters});
const edit=(s,...args)=>s.apply(command(s,...args));
const area=(column,lo=2,hi=5)=>"'Other'!$"+column+'$'+lo+':$'+column+'$'+hi;
const add={kind:'sheet.addChart',sheetId:first,chartType:'bar',legend:true,seriesNameFormula:"'Other'!$B$1",
  title:'Counts',name:'Reports',categoriesFormula:area('A'),valuesFormula:area('B'),
  anchor:{kind:'oneCell',from:{row:3,column:5},width:300,height:180}};
const instrument=process.argv[3];
after(()=>{if(instrument)writeFileSync(instrument,JSON.stringify(record,null,2)+'\n')});
function reject(s,op,pattern){
  const before=s.ast(),state=s.state(),bytes=s.serialize(),audit=s.auditTrail();
  assert.throws(()=>s.apply(op),pattern);
  assert.equal(s.ast(),before);assert.deepEqual(s.state(),state);assert.deepEqual(s.serialize(),bytes);assert.deepEqual(s.auditTrail(),audit);
}
function schema(bytes,strict,reason,invalid2026=false){
  assert.ok(editions.every(Boolean),'Set MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT');
  for(const [index,folder] of editions.entries()){
    const path=join(folder,strict?'schema1':'schema4','dml-chart.xsd');
    const r=spawnSync('xmllint',['--noout','--nonet','--schema',path,'-'],{input:bytes});
    const shouldReject=index===1&&invalid2026;
    assert.equal(r.status,shouldReject?3:0,reason+' '+r.stderr?.toString());
    record.checks.push({reason,strict,edition:index?'ISO2026':'ECMA',sha256:digest(bytes),valid:!shouldReject});
  }
}
function round(s,reason,check,id=first,invalid2026=false){
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes,parts=unzipSync(bytes);
    const copy=open(file,bytes,options);
    try{
      assert.deepEqual(copy.ast().parseDiagnostics,[]);
      const strict=copy.ast().workbook.conformance==='strict';
      const part=drawing(copy,id).chartPartPath,shapes=chart(copy,id).userShapes;
      schema(parts[part],strict,reason+' '+mode,invalid2026);
      if(shapes)schema(parts[shapes.part],strict,reason+' shapes '+mode);
      check(copy,parts,strFromU8(parts[part]));
    }finally{copy.close()}
  }
}
function setup(strict,preview=false){
  const s=blank(file,{preview});
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  s.apply({kind:'workbook.addSheet',name:'Other'});
  s.apply({kind:'sheet.setRange',sheet:second,startCell:'A1',
    values:[['Cat','Amount','Axis','Forecast'],['One',2,3,8],['Two',-1,null,0],[null,null,9,12],['Four',20,10,null]]});
  return s;
}
function axes(c,kind){
  assert.equal(c.plots[0].type,kind);
  const [a,b]=c.axes;
  assert.equal(a.crossesAxisId,b.id);assert.equal(b.crossesAxisId,a.id);
  assert.deepEqual(c.plots[0].axisIds,[a.id,b.id]);
}
const profile=command=>({...command,argumentProfile:Object.keys(command).filter(k=>k!=='kind').sort().map(k=>{
  const v=command[k];
  const t=k==='anchor'?v.kind:k==='chartType'?v:v===null?'null':typeof v==='boolean'?String(v):typeof v;
  return k+'='+t;
}).join(','),commandVersion:1});
async function withChartAgent(run){
  const tmp=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-linked-chart-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  let runtime;
  try{
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(tmp,'Home');
    const project=join(tmp,'Project'),path=join(project,file);
    mkdirSync(project);
    const s=setup(false);
    try{writeFileSync(path,s.serialize())}finally{s.close()}
    const original=readFileSync(path);
    runtime=new RunningTree(join(tmp,'runtime'));
    const {id:workspace}=await runtime.dispatch('workspace.add',{name:'Chart',path:project});
    const openFile=()=>runtime.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
      assert.ok(result.ok,result.text);return JSON.parse(result.text);
    };
    const read=async xlsx=>{
      const result=await tool('document_read',{xlsx});
      assert.equal(result.content.kind,'xlsx.ast-selection');return result;
    };
    const locate=async()=> (await read({scope:'objects',sheetId:first})).content.xlsx.items.find(i=>i.drawingKind==='chart').id;
    const object=async()=> (await read({scope:'object',sheetId:first,query:await locate()})).content.xlsx;
    const apply=async(command,direction)=>tool('document_edit',{revision:(await read({scope:'overview'})).document.revision,
      ...(direction?{direction}:{command})});
    const save=async()=>{
      assert.deepEqual(readFileSync(path),original);
      await tool('document_save',{});await runtime.dispatch('document.discard',{id});
      ({id}=await openFile());
    };
    await run({apply,locate,object,save});
  }finally{
    if(runtime)await runtime.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(tmp,{recursive:true,force:true,maxRetries:3});
  }
}
export {open,first,second,file,options,sample,drawing,chart,series,query,set,command,edit,area,add,reject,round,setup,axes,profile,withChartAgent};
