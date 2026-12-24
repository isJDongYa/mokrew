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
// Compare independent compiler builds on immutable originals and isolated outputs.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { sha256 as digest } from '../pptx-external-agent-roundtrip.mjs';
import { comparisonBuilds } from './support/comparison-builds.mjs';
import { archiveModes } from './support/native-edits.mjs';

const { baseline:before, candidate:after, output:out, builds, load:moduleAt, runtime, read:source } = comparisonBuilds('slide-binding');
const load=async tree=>{
  const {createPptxDocumentSession:open}=await runtime(tree,'session');
  const {parsePptxDocument:parse}=await runtime(tree,'parser/document');
  const {compilePptxArchive:compile}=await runtime(tree,'compiler/package');
  const {readOoxmlArchive}=await moduleAt(tree,'document/dist/opc/opc/package.js');
  const parts=data=>Object.fromEntries(readOoxmlArchive(data,{packIri:true}));
  return {open,parse,compile,parts};
};
const baseline=await load(before),candidate=await load(after);
const report={builds,cases:[],rejected:[]};
const regular=source('pptx-01-operations-briefing.pptx');
const large=source('pptx-70-large-composite-geometry.pptx');
const strict=source('pptx-37-strict-channel-survey.pptx');
const signed=source('pptx-39-signed-dispatch-register.pptx');
const locked=source('regressions/xsd-modify-verifier/pptx-transitional-portable-modify-verifier.pptx');
const special=source('pptx-38-interleaved-dispatch.pptx');
function variant(mutate) {
  const parts=unzipSync(regular);
  const edit=(name,fn)=>{
    const old=Buffer.from(parts[name]).toString(),result=fn(old);
    assert.notEqual(result,old);
    parts[name]=Buffer.from(result);
  };
  mutate(parts,edit);
  return Buffer.from(zipSync(parts,{mtime:new Date(2026,11,16,12)}));
}
const slide='ppt/slides/slide1.xml';
const relations='ppt/_rels/presentation.xml.rels';
const renamed=variant((parts,edit)=>{
  for(const part of Object.keys(parts)){
    if(part.endsWith('.rels')||part==='[Content_Types].xml'){
      if(Buffer.from(parts[part]).toString().includes('slide1.xml'))edit(part,s=>s.replaceAll('slide1.xml','north.xml'));
    }
    if(part===slide||part==='ppt/slides/_rels/slide1.xml.rels'){
      parts[part.replace('slide1.xml','north.xml')]=parts[part];delete parts[part];
    }
  }
});
const alternative=variant((parts,edit)=>edit(slide,xml=>xml.replace('<p:sld ',
  '<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:probe="urn:unsupported:binding" mc:Ignorable="probe" ')
  .replace('</p:sld>','<mc:AlternateContent><mc:Choice Requires="probe"><probe:feature value="preserve"/></mc:Choice><mc:Fallback/></mc:AlternateContent></p:sld>')));
function command(page,kind){
  const target={slideId:page.id,shapeId:'2'};
  if(kind==='native')return {kind:'presentation.formatTextRange',...target,range:{start:0,end:2},style:{fontSize:31}};
  if(kind==='link')return {kind:'presentation.setTextHyperlink',...target,range:{start:0,end:3},hyperlink:{kind:'internal',targetSlideId:'257'}};
  if(kind==='characters'){
    const expected=page.elements.find(el=>el.id==='2').textBody.paragraphs[0].runs[0].text;
    return {kind:'presentation.setShapeTextCharacters',...target,replacements:[{paragraphIndex:0,runIndex:0,expected,text:'v'+expected}]};
  }
  if(kind==='master')return {kind:'presentation.setSlideMasterShapes',slideId:page.id,showMasterShapes:!page.showMasterShapes};
  return {kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
}
const observe=(page,kind)=>{
  if(kind==='hidden')return page.hidden;
  if(kind==='master')return page.showMasterShapes;
  const run=page.elements.find(el=>el.id==='2').textBody.paragraphs[0].runs[0];
  if(kind==='native')return run.fontSize;
  if(kind==='link')return run.hyperlink;
  return run.text;
};
function test(label,input,kind='hidden',index=0){
  const row={label,kind,index,source:digest(input),outputs:[]};
  const initial=baseline.parts(input);
  const outputs=new Map();
  for(const [tag,engine] of [['control',baseline],['candidate',candidate]]){
    const doc=engine.open(label+'.pptx',input);
    try{
      const page=doc.ast().presentation.slides[index],cmd=command(page,kind);
      if(label==='protected'){
        assert.throws(()=>doc.apply(cmd));
        assert.deepEqual(doc.serialize(),input);
        doc.assertEditable('Mokrew 口令🧪 sample');
      }
      const prior=doc.ast();
      assert.ok(doc.preflight(cmd).changed);
      assert.equal(doc.ast(),prior);
      assert.equal(doc.apply(cmd).changed,true);
      const edited=doc.ast(),expected=observe(edited.presentation.slides[index],kind);
      assert.notDeepEqual(expected,observe(page,kind));
      assert.ok(doc.undo());assert.equal(doc.ast(),prior);
      assert.deepEqual(doc.serialize(),input);
      assert.ok(doc.redo());assert.equal(doc.ast(),edited);
      row.target={id:page.id,relationshipId:page.relationshipId,part:page.partPath,dirtyFields:edited.dirtyFields};
      for(const archiveMode of archiveModes){
        const bytes=doc.serialize({archiveMode});
        const hash=digest(bytes);
        if(tag==='control')outputs.set(archiveMode,hash);
        else assert.equal(hash,outputs.get(archiveMode),label+' '+archiveMode+' bytes');
        const output=label+'-'+tag+'-'+archiveMode+'.pptx';
        fs.writeFileSync(join(out,output),bytes,{flag:'wx'});
        const disk=fs.readFileSync(join(out,output));
        assert.equal(digest(disk),hash);
        const parts=engine.parts(disk);
        const changed=Object.keys(parts).filter(path=>!initial[path]||Buffer.compare(initial[path],parts[path])!==0).sort();
        assert.equal(Object.keys(initial).filter(path=>!parts[path]).length,0);
        if(kind!=='link')assert.deepEqual(changed,[page.partPath]);
        if(label==='alternate')assert.match(Buffer.from(parts[slide]).toString(),/probe:feature value="preserve"/u);
        const cold=engine.open(output,disk);
        try{
          const actual=cold.ast().presentation.slides[index];
          assert.deepEqual([actual.id,actual.relationshipId,actual.partPath],[page.id,page.relationshipId,page.partPath]);
          assert.deepEqual(observe(actual,kind),expected);
        }finally{cold.close()}
        row.outputs.push({output,archiveMode,hash,changed,unchanged:Object.keys(initial).length-changed.length});
      }
    }finally{doc.close()}
  }
  report.cases.push(row);
  console.log(label,'both builds and modes verified');
}
function reject(label,action,pattern){
  assert.throws(action,error=>{
    assert.match(String(error.message),pattern,label);
    report.rejected.push({label,error:String(error.message).slice(0,170)});
    return true;
  });
}
try{
  test('P046',regular);test('P115',large);
  test('P046-master',regular,'master');
  test('P046-text',regular,'native');test('P115-text',large,'native',2);
  test('P046-characters',regular,'characters');
  test('P046-link',regular,'link');
  test('strict',strict);test('noncanonical',renamed);test('alternate',alternative);
  test('protected',locked);test('interleaved',special);
  const protectedDoc=candidate.open('signed.pptx',signed);
  try{
    reject('signed',()=>protectedDoc.apply(command(protectedDoc.ast().presentation.slides[0],'hidden')),/digitally signed/u);
    assert.deepEqual(protectedDoc.serialize(),signed);
  }finally{protectedDoc.close()}
  const doc=candidate.open('binding.pptx',regular);
  try{
    const first=doc.ast().presentation.slides[0];
    doc.apply(command(first,'hidden'));
    const snapshot=doc.ast(),p=snapshot.presentation;
    const {entries}=candidate.parse(regular);
    for(const [key,value] of [['relationshipId',undefined],['partPath',undefined],['partPath','ppt/slides/mismatch.xml']]){
      const edited={...snapshot,presentation:{...p,slides:p.slides.map((s,i)=>i?s:{...s,[key]:value})}};
      reject('AST-'+key+'-'+(value?'renamed':'missing'),()=>candidate.compile(edited,entries),
        value?/compiled slide identity differs/u:/Missing PPTX slide binding/u);
    }
    for(const [key,value] of [['relationshipId',p.slides[1].relationshipId],['partPath',p.slides[1].partPath]]){
      const edited={...snapshot,presentation:{...p,slides:p.slides.map((s,i)=>i?s:{...s,[key]:value})}};
      reject('AST-'+key,()=>candidate.compile(edited,entries),/compiled slide identity differs/u);
    }
    const relocated=new Map(entries);
    relocated.set(relations,Buffer.from(Buffer.from(entries.get(relations)).toString()
      .replaceAll('slide1.xml','temporary.xml').replaceAll('slide2.xml','slide1.xml').replaceAll('temporary.xml','slide2.xml')));
    reject('rebound-rels',()=>candidate.compile(snapshot,relocated,entries),/compiled slide identity differs/u);
    const broken=new Map(entries);
    broken.delete(p.slides[1].partPath);
    reject('missing-unedited-slide',()=>candidate.compile(snapshot,broken,entries),/missing|not found/u);
    const malformed=new Map(entries);
    malformed.set(p.slides[1].partPath,Buffer.from('<broken>'));
    reject('invalid-unedited-slide',()=>candidate.compile(snapshot,malformed,entries),/invalid|missing|XML|closed/iu);
  }finally{doc.close()}
  assert.equal(report.cases.length,12);
  assert.equal(report.rejected.length,9);
  report.ok=true;
}finally{
  fs.writeFileSync(join(out,'report.json'),JSON.stringify(report,null,2)+'\n');
}
