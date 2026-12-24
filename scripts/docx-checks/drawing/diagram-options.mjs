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
import { installed, buildId, documentCheck } from '../../document-check.mjs';
import { loadIsoCatalog } from '../../check-docx-iso-catalog.mjs';
const files=documentCheck('docx', 'diagram-options');
const out=files.output;
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { readFileSync,writeFileSync } from 'node:fs';
import { unzipSync,zipSync,strFromU8,strToU8 } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
import { diagramCases } from './diagram-option-cases.mjs';

const base=files.root;
const file='docx-55-canal-operation-smartart.docx';
const original=join(base,'__echoink_document_fixtures__','docx',file);
const trial=join(out,file);
const sha=data=>createHash('sha256').update(data).digest('hex');
const build=buildId;
const unpack=p=>unzipSync(p);
const pack=parts=>Buffer.from(zipSync(parts,{level:1,mtime:new Date(2025,0,1)}));
const doc='word/document.xml',rels='word/_rels/document.xml.rels';
const paths={data:'word/diagrams/data1.xml',layout:'word/diagrams/layout1.xml',
  colors:'word/diagrams/colors1.xml',quickStyle:'word/diagrams/quickStyle1.xml'};
const update=(drawingId,values)=>({kind:'word.updateDiagram',drawingId,...values});
const diagrams=s=>s.ast().word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(d=>d?.drawingKind==='diagram');
const diagram=(s,id)=>diagrams(s).find(d=>d.drawingId===id)?.diagram;
const read=(s,id,offset=0)=>s.read({scope:'diagrams',id,offset,limit:32}).word;
const title='Control updated';
function strictFixture(source) {
  // Only for the Strict fixture: D088's application defaults include obsolete
  // shapes and a Transitional table style. Preserve all four loaded diagram parts.
  const parts=unpack(source);
  const replace=(key,fn)=>{parts[key]=strToU8(fn(strFromU8(parts[key])))};
  replace('word/settings.xml',s=>s.replace(/<w:shapeDefaults>.*?<\/w:shapeDefaults>/su,''));
  for(const name of ['styles','stylesWithEffects']) replace('word/'+name+'.xml',s=>s.replace(/<w:tblPr>.*?<\/w:tblPr>/su,''));
  replace('word/fontTable.xml',s=>s.replace(/<w:charset w:val="00"\/>/gu,''));
  for(const key of ['word/theme/theme1.xml',...Object.values(paths)])replace(key,s=>s.replace(
    /<a:(?:gs|scrgbClr|alpha|alphaMod|alphaOff|satMod|satOff|tint|shade|lumMod|lumOff|hueMod|ptExpand|spcPct|fillToRect|tileRect|relOff) [^<>]*>/gu,
    v=>v.replace(/\b(pos|val|g|l|t|r|b|sx|sy|tx|ty)="(-?\d+)"/gu,(_,n,x)=>n+'="'+(Number(x)/1000)+'%"')));
  return pack(parts);
}

function history(s,op) {
  const before=s.ast(),old=s.save();
  const applied=s.apply(op);
  assert.ok(applied.changed);
  const after=s.ast(),next=s.save();
  assert.notEqual(after,before);
  assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.save(),old);
  assert.ok(s.redo());assert.equal(s.ast(),after);assert.deepEqual(s.save(),next);
  return {bytes:next,changed:applied.changedParts};
}
function refuse(s,op){
  const before=s.ast(),old=s.save(),status=s.state();
  assert.throws(()=>s.apply(op));
  assert.equal(s.ast(),before);assert.deepEqual(s.save(),old);assert.deepEqual(s.state(),status);
}
async function fixtures(){
  writeFileSync(trial,readFileSync(original));
  const source=readFileSync(trial);
  assert.ok(sha(source).startsWith('47e00f93372f'));
  const s=open(trial,source);
  const afterParagraphId=s.ast().word.blocks.find(b=>b.type==='paragraph'&&b.text.length).id;
  const {bytes:transitional}=history(s,{kind:'word.insertDiagram',afterParagraphId,layout:'mind',
    items:[{text:'North',shape:'roundRect',depth:0},{text:'South',shape:'diamond',depth:1}]});
  assert.equal((await s.validateSchema()).issueCount,0);
  s.close();
  let strict;
  const copy=open(trial,strictFixture(transitional));
  const conversion=await copy.convertConformance('strict',data=>{strict=data});
  assert.ok(conversion.ready,JSON.stringify(conversion.issues?.slice(0,2)));copy.close();
  return {source,transitional,strict};
}

function lookup(s,part,key) {
  const data=diagram(s,'1').definitions.find(c=>c.part===part);
  const index=data.options.findIndex(o=>o.key===key);
  assert.ok(index>=0,key+' was not read in '+part);
  const item=read(s,'1',index).diagram.definitions.find(c=>c.part===part).items[0];
  assert.deepEqual(item,data.options[index],key+' projection mismatch');
  return item;
}
function schemas(family,xml,iso,test){
  const files=new Map([['source.xml',strToU8(xml)]]);
  const records={};
  for(const [version,tool] of [['v2016',{validateOoxmlSchema}],['v2026',iso]]) {
    if(!tool)continue;
    const model=tool.validateOoxmlSchema(files,[{path:'source.xml',contentType:'application/xml'}],family);
    assert.equal(model.checkedParts,1);
    assert.equal(model.issueCount===0,!(test.error && !(version==='v2026' && test.legacy)),JSON.stringify(model.issues.slice(0,2)));
    if(test.error && !(version==='v2026'&&test.legacy))assert.ok(model.issues.some(i=>i.xpath.includes(test.error)),JSON.stringify(model.issues.slice(0,2)));
    records[version]=model.issues.map(i=>i.xpath);
  }
  return records;
}
async function runOne({test,packets,iso,family,control,command}) {
  const {name,part,changes,readings,issue,host,error,legacy,ids,xml,expected,raw}=test;
  const path=paths[part];
  const id=family+'-'+name;
  const input=pack({...packets,[path]:strToU8(xml),...(host?{[doc]:strToU8(host)}:{})});
  const row={name,part,ids,family,changes,issue,error,legacy,raw,stages:{}};
  let s;
  const cold=async(stage,bytes)=>{
    s?.close();
    const filename=join(out,id+'-'+stage+'.docx');
    writeFileSync(filename,bytes);
    const data=readFileSync(filename);
    s=open(filename,data);
    assert.deepEqual(s.save(),data);
    assert.equal(s.ast().word.documentFamily,family);
    const archive=unpack(data);
    const target=strFromU8(archive[path]);
    assert.equal(target,stage==='edit'?expected:xml);
    assert.equal(strFromU8(archive[doc]),host??strFromU8(packets[doc]));
    assert.deepEqual(archive[rels],packets[rels]);
    for (const other of [...Object.values(paths),'word/diagrams/drawing1.xml']) {
      if(other!==path)assert.deepEqual(archive[other],packets[other]);
    }
    const model=diagram(s,control.id);
    assert.equal(model.nodes.find(n=>n.id===control.node).text,stage==='input'?'North':title);
    const stamp={hash:sha(data),target:sha(archive[path]),host:sha(archive[doc]),relation:sha(archive[rels]),
      control:sha(archive[control.part]),...(test.skipHost?{}:schemas(family,test.reference??target,iso,test))};
    if (issue && issue.startsWith('diagram-')) {
      const diag=s.ast().word.partDiagnostics?.filter(d=>d.code===issue&&d.drawingId==='1');
      assert.ok(diag?.length,name+' '+JSON.stringify(s.ast().word.partDiagnostics));
      stamp.diagnostics=diag;
    }
    if(changes||readings){
      stamp.options=[];
      for(const one of [...(changes??[]),...(readings??[])]){
        const item=lookup(s,part,one.key);
        const value=stage==='edit' && one.value!==undefined ? one.value : one.expected;
        assert.equal(item.value,value,one.key);
        if(one.unit)assert.equal(item.unit,stage==='edit'?(one.afterUnit??one.unit):one.unit);
        assert.equal(item.issue,one.issue);
        if(one.defaulted!==undefined)assert.equal(Boolean(item.defaulted),one.defaulted && !(stage==='edit'&&one.value!==undefined));
        stamp.options.push(item);
      }
    }
    row.stages[stage]=stamp;
  };
  const definition=options=>update('1',{definition:{part,options}});
  try {
    await cold('input',input);
    if(test.reject) {
      refuse(s,definition(test.reject));
      row.rejected=true;
    }
    if(changes&&test.guard){
      const op=changes[0];
      for(const bad of [[op,op],[{...op,expected:'stale'}],[{...op,key:'layout.extLst[0]@uri'}],
        [op,{...op,key:'layout.invalid'}],[],[{...op,value:test.guard}]])refuse(s,definition(bad));
      row.rejections=6;
    }
    const near=history(s,command);
    await cold('near',near.bytes);
    assert.notEqual(row.stages.input.control,row.stages.near.control);
    assert.equal(row.stages.near.target,row.stages.input.target);
    assert.deepEqual(row.stages.input.v2016,row.stages.near.v2016);
    assert.deepEqual(row.stages.input.v2026,row.stages.near.v2026);
    if(changes){
      const direct=history(s,definition(changes));
      assert.deepEqual(direct.changed,[path]);
      await cold('edit',direct.bytes);
      assert.equal(row.stages.edit.control,row.stages.near.control);
      assert.notEqual(row.stages.edit.target,row.stages.near.target);
    }
  }finally{s?.close()}
  return row;
}

const smoke=/^(?:direction-0|hue-0|type-axis-1|alg-0|constraint-type-1|axis-list-invalid|point-type-2|label-style-0|model-link-0|flowDir-param-bad|layout-gallery|pair-horzAlign|relative-condition|ref-no-dm|ref-valid)$/u;
async function runDiagrams(iso){

  const {source,...templates}=await fixtures();
  const report={input:sha(source),build:build(),editions:iso?.expected,cases:[],errors:[]};
  const dump=()=>writeFileSync(join(out,'diagrams.json'),JSON.stringify(report,null,2)+'\n');
  for(const [family,bytes]of Object.entries(templates)){
    const s=open(trial,bytes);
    const adjacent=diagrams(s).find(d=>d.drawingId!=='1');
    const control={id:adjacent.drawingId,node:adjacent.diagram.nodes.find(n=>n.text==='North').id,part:adjacent.diagram.parts.data};
    const command=update(control.id,{nodes:[{id:control.node,text:title}]});s.close();
    const packets=unpack(bytes),parts=Object.fromEntries(Object.entries(paths).map(([key,p])=>[key,strFromU8(packets[p])]));
    const all=diagramCases(family,parts,strFromU8(packets[doc]));
    assert.equal(all.length,new Set(all.map(i=>i.name)).size);
    const filter=process.env.MOKREW_DIAGRAM_CASES;
    const selected=all.filter(i=>filter?new RegExp(filter,'u').test(i.name):iso||smoke.test(i.name));
    console.log(family,selected.length,'of',all.length);assert.ok(selected.length);
    for (const [idx,test] of selected.entries()){
      try {
        report.cases.push(await runOne({test,packets,iso,family,control,command}));
      }catch(error){
        const problem={name:test.name,family,error:error.message.slice(0,280),at:error.stack.split('\n').find(l=>l.includes('/scripts/'))};
        console.error(test.name,problem.error);
        report.errors.push(problem);
        if(report.errors.length>=12){dump();throw error}
      }
      if(idx%75===0)dump();
    }
  }
  dump();assert.deepEqual(readFileSync(original),source);assert.equal(build(),report.build);
  assert.equal(report.errors.length,0);
  console.log(report.build,report.cases.length,'diagram cases');
}
const archives=process.env.MOKREW_DOCX_ISO_SCHEMAS;
await runDiagrams(archives ? await loadIsoCatalog(archives) : undefined);
