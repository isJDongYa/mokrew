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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { documentSamples } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { session } from './support/deck.mjs';
import { applyWithHistory, archiveModes, editions, validateParts as verify, writeCopy } from './support/native-edits.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { fixtures, sample, output: out } = documentSamples('pptx','shared-owners');
const { createPptxDocumentSession: open } = await session();
const independent = phase => verifyParts('shared-owners-parts',[phase,fixtures,out]);
independent('plan');
const {validatePptxSchema}=await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const {readOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await installed('document/dist/opc/ooxml/schemaValidation.js');
const json=name=>JSON.parse(readFileSync(join(out,name+'.json')));
const record=(name,data)=>writeFileSync(join(out,name+'.json'),JSON.stringify(data)+'\n');
const read=path=>readFileSync(join(out,path));
const change=(doc,command)=>applyWithHistory(doc,command).changedParts;
for (const media of ['gauge-quicktime.mov','gauge-tone.wav','gauge-video.mp4']) {
  assert.deepEqual(read('media/'+media),sample('regressions/xsd-dml-media-build/media/'+media));
}
async function save(doc,source,id,stage,index,changed){
  const writes=[];
  for(const archiveMode of archiveModes){
    const file=id+'-'+stage+'-'+archiveMode+'.pptx',path=join(out,file);
    const bytes=writeCopy(doc,path,archiveMode),actual=readOoxmlArchive(bytes);
    const diff=[...new Set([...actual.keys(),...source.keys()])].filter(k=>!source.has(k)||!actual.has(k)||sha(actual.get(k))!==sha(source.get(k))).sort();
    if(stage==='neighbor')assert.deepEqual(diff,changed);
    const reopened=open(path,bytes);
    try{
      const expected=doc.ast().presentation.slides[index];
      const page=reopened.ast().presentation.slides[index];
      assert.equal(page.id,expected.id);
      assert.equal(page.hidden,expected.hidden);
      assert.deepEqual(page.elements.map(n=>[n.id,n.type]),expected.elements.map(n=>[n.id,n.type]));
      const reports=await verify(reopened,page.partPath);
      writes.push({file,slide:page.partPath,sha256:sha(bytes),diff,reports});
    }finally{reopened.close()}
  }
  return writes;
}
for(const family of ['S','T']){
  const plan=json(family);
  const anchor=join(fixtures,plan.anchor);
  for(const [name,hash] of Object.entries(plan.sources)) assert.equal(sha(sample(name)),hash);
  const bytes=sample(plan.anchor);
  for(const {name,digest} of plan.records)test(name+' adjacent edit, slide import and independent cold reads',async()=>{
    const file=name+'.pptx',input=read(file);
    assert.equal(sha(input),digest);
    const doc=open(join(out,file),input),control=open(anchor,bytes);
    try{
      const reports=[];
      for(const part of Object.values(plan.paths))reports.push(...await verify(doc,part));
      const page=doc.ast().presentation.slides[0];
      const command={kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
      const dirty=change(doc,command);
      const adjacent=await save(doc,readOoxmlArchive(input),name,'neighbor',0,dirty);
      const position=control.ast().presentation.slides.length;
      const target={kind:'presentation.importSlides',theme:'source',position,slideNumbers:[1]};
      const added=change(control,{...target,dataBase64:input.toString('base64')});
      const imported=await save(control,readOoxmlArchive(bytes),name,'import',position,added);
      record(name+'-result',{name,digest,reports,command,target,writes:[...adjacent,...imported]});
    }finally{doc.close();control.close()}
  });
  test(family+' fields, ordering, relationship identity and namespace probes',async()=>{
    const source=read(family+'0.pptx'),cases=json(family+'-probes'),evidence=[];
    const index=readOoxmlArchive(source),link='ppt/diagrams/_rels/layout1.xml.rels';
    const refs=Buffer.from(index.get(link)).toString();
    const extra=refs.replace('rId_Poster_影像','rWrong').match(/<Relationship\s[^>]*\/>/u)[0].replace('/image"','/hyperlink"');
    index.set(link,Buffer.from(refs.replace('</Relationships>',extra+'</Relationships>')));
    for(const {xml,...item} of cases) {
      assert.equal(sha(xml),item.hash);
      const part=plan.paths[item.owner],previous=index.get(part);
      index.set(part,Buffer.from(xml));
      const results=[];
      for(const edition of editions) {
        const report=await validatePptxSchema(index,{part,edition});
        assert.equal(report.checkedParts,1,part);
        assert.equal(report.invalidParts,item.valid?0:1,item.name+JSON.stringify(report.issues.slice(0,1)));
        const issue=report.issues[0];
        if(!item.valid){
          assert.equal(issue.part,part);assert.ok(issue.xpath);
          if(item.xsd)assert.equal(issue.code,'diagram-layout-image');
        }
        results.push({edition,xpath:issue?.xpath,code:issue?.code});
      }
      index.set(part,previous);
      evidence.push({...item,results});
    }
    const label=family==='S'?'Strict':'Transitional';
    const iso2026=readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
    const base=family==='S'?'http://purl.oclc.org/ooxml/':'http://schemas.openxmlformats.org/';
    const drawing=base+(family==='S'?'drawingml/main':'drawingml/2006/main');
    const rel=base+(family==='S'?'officeDocument/relationships':'officeDocument/2006/relationships');
    const tag='<a:videoFile xmlns:a="'+drawing+'" xmlns:r="'+rel+'"';
    for(const [suffix,valid] of [[' r:link="r1"/>',true],[' r:link="r1"><a:extLst/></a:videoFile>',true],
      ['/>',false],[' r:embed="r1"/>',false],[' r:link="r1"><a:videoFile r:link="r1"/></a:videoFile>',false]]){
      const path='videoFile.xml',xml=tag+suffix;
      const results=[{},{iso2026}].map(options=>{
        const report=validateOoxmlSchema(new Map([[path,Buffer.from(xml)]]),[{path,contentType:'application/xml'}],
          family==='S'?'strict':'transitional',undefined,options);
        assert.equal(report.checkedParts,1);
        assert.equal(report.invalidParts,valid?0:1);
        if(!valid)assert.ok(report.issues[0].xpath);
        return {xpath:report.issues[0]?.xpath};
      });
      evidence.push({id:'DG-007',name:'global-video',xml,valid,results});
    }
    record(family+'-validation',evidence);
  });
}

test('RR-001 imported XML IDs preserve NCName syntax without relaxing other update paths',async()=>{
  const {updateOoxmlRelationships}=await installed('document/dist/opc/ooxml/relationships.js');
  const part='ppt/diagrams/layout1.xml',links='ppt/diagrams/_rels/layout1.xml.rels';
  const entries=readOoxmlArchive(read('T0.pptx'));
  const command=(id,opts={relationshipIdSyntax:'ncname'})=>updateOoxmlRelationships(entries,part,{
    ...opts,upsert:[{id,type:'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target:'../media/dml-fixture-poster.png',targetMode:'Internal'}]});
  const valid=['rId_影像','漢字','a\u0300','b·x','α2','\u{10000}','\u{effff}'];
  const invalid=['','0','9x','x:other','id id','a<','·x','a\u0001','\u0301x','\u{f0000}'];
  for(const id of valid){
    assert.throws(()=>command(id,{}),/Id is invalid/u);
    command(id);
    assert.ok(Buffer.from(entries.get(links)).toString().includes('Id="'+id+'"'));
  }
  for(const id of invalid){
    const before=sha(entries.get(links));
    assert.throws(()=>command(id),/Id is invalid/u);
    assert.equal(sha(entries.get(links)),before);
  }
  record('ncname',{valid,invalid});
});

test('DG-246 a local VML subshape is addressable, an unrelated shape ID is not',async()=>{
  const {zipSync,unzipSync}=await import('fflate');
  const input='regressions/xsd-vml-office-math/pptx-v004-transitional-vml-equation-array-and-matrix.pptx';
  const source=sample(input),part='ppt/slides/slide1.xml';
  const make=(id,owner='2',slide=part)=>{
    const parts=unzipSync(source);
    const markup='<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst>'
      +'<p:animEffect transition="in" filter="blinds(horizontal)"><p:cBhvr><p:cTn id="7" dur="500"/>'
      +'<p:tgtEl><p:spTgt spid="'+owner+'"><p:subSp spid="'+id+'"/></p:spTgt></p:tgtEl></p:cBhvr></p:animEffect>'
      +'</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
    const original=Buffer.from(parts[slide]).toString();
    const xml=original.replace('</p:sld>',markup+'</p:sld>');
    assert.notEqual(xml,original);
    parts[slide]=Buffer.from(xml);
    return zipSync(parts);
  };
  const rows=[];
  for(const id of ['_x0000_s1026','_x0000_s1027']){
    const bytes=make(id),label='P255-'+id;
    const doc=open(input,bytes),control=open(input,source);
    try{
      const page=doc.ast().presentation.slides[0];
      const dirty=change(doc,{kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden});
      const neighbor=await save(doc,readOoxmlArchive(bytes),label,'neighbor',0,dirty);
      const position=control.ast().presentation.slides.length;
      const added=change(control,{kind:'presentation.importSlides',position,slideNumbers:[1],theme:'source',dataBase64:Buffer.from(bytes).toString('base64')});
      const imported=await save(control,readOoxmlArchive(source),label,'import',position,added);
      for(const row of [...neighbor,...imported]){
        const parts=unzipSync(read(row.file));
        assert.match(Buffer.from(parts[row.slide]).toString(),new RegExp('<p:subSp spid="'+id+'"','u'));
      }
      rows.push({id,input:sha(source),variant:sha(bytes),neighbor,imported});
    }finally{doc.close();control.close()}
  }
  for(const bytes of [make('_x0000_s1079'),make('_x0000_s1026','_x0000_s1027'),
    make('_x0000_s1026','2','ppt/slides/slide2.xml')]) assert.throws(()=>open(input,bytes),/missing local shape/u);
  record('legacy-token',rows);
});

test('independent chart, theme, diagram, media and VML ownership checks', () => independent('verify'));
