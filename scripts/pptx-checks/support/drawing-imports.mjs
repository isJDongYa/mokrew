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
import { applyWithHistory as edit } from './native-edits.mjs';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';
import { donors, open, readOoxmlArchive, validateOoxmlSchema, verifyWrites } from './declaration-imports.mjs';
import { installed } from '../../document-check.mjs';

const { writeOoxmlArchive, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const out = process.argv[2];

function check(slide,variant,ordinal,graphic){
  if(graphic)return checkGraphic(slide,variant);
  for(const base of [700,800]){
    const v=base===700?variant:1;
    const [text,picture,connector,group]=[0,1,2,3].map(i=>slide.elements.find(s=>s.id===String(base+i)));
    assert.equal(text.text,'Revision '+v+'\n'+(ordinal??(v?7:3))+'\nOther');
    assert.equal(text.geometry.kind,'custom');
    assert.equal(text.fill.kind,'gradient');
    assert.equal(text.line.join,v?'bevel':'miter');
    assert.equal(text.textBody.properties.overflow,v?'shape-autofit':'text-autofit');
    assert.equal(Math.sign(text.textBody.properties.leftInset),v?1:-1);
    assert.equal(picture.line.join,v?'round':'miter');
    assert.equal(picture.fill.mode,v?'stretch':'tile');
    assert.equal(picture.fill.relationshipId,'rIdPicture');
    assert.deepEqual(connector.startConnection,{shapeId:String(base+v),index:v});
    assert.deepEqual(connector.endConnection,{shapeId:String(base+1-v),index:3-v});
    assert.equal(Object.keys(connector.locks).length,10);
    assert.ok(Object.values(connector.locks).every(value=>value===Boolean(v)));
    assert.equal(group.children[0].fill.kind,v?'group':'none');
  }
  return {part:slide.partPath,variant};
}

function save(doc, plan, label, expectations) {
  return verifyWrites(out, doc, plan, label, (slides, archive) => {
    const targets=expectations.map(({index,variant,ordinal})=>check(slides[index],variant,ordinal,plan.graphic));
    const response=validateOoxmlSchema(archive,targets.map(item=>({path:item.part,contentType:'application/xml'})),
      plan.family==='S'?'strict':'transitional');
    assert.equal(response.checkedParts,targets.length);
    assert.equal(response.invalidParts,0,JSON.stringify(response.issues.slice(0,2)));
    return targets;
  });
}

for(const id of ['P225','P227']){
  const plan=JSON.parse(readFileSync(join(out,id+'-plan.json')));
  const input = donors(plan, out);
  test(plan.id+' paired drawing and text imports',async()=>{
    const [control,source]=input.map(bytes=>open(plan.name,bytes));
    try{
      const slides=source.ast().presentation.slides;
      const index=slides.findIndex(s=>s.partPath===plan.part);
      assert.ok(index>0);
      const position=slides.length;
      check(control.ast().presentation.slides[index],0,undefined,plan.graphic);
      check(slides[index],1,undefined,plan.graphic);
      const result={id};
      if(plan.graphic){
        result.reports=[...await graphicReport(control,plan,0),...await graphicReport(source,plan,1)];
        result.unknown=await nestedUnknown(input[1],plan);
      }
      edit(source,{kind:'presentation.setSlideHidden',slideId:slides[0].id,hidden:!slides[0].hidden});
      result.adjacent=save(source,plan,'adjacent',[{index,variant:1}]);
      edit(control,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[index+1],
        dataBase64:input[1].toString('base64')});
      const ordinal=position+(control.ast().presentation.properties.firstSlideNumber??1);
      check(control.ast().presentation.slides[position],1,ordinal,plan.graphic);
      result.imports=save(control,plan,'import',[{index,variant:0},{index:position,variant:1,ordinal}]);
      writeFileSync(join(out,id+'-result.json'),JSON.stringify(result)+'\n');
    }finally{control.close();source.close()}
  });
  test(plan.id+' validate the same native declaration context in both editions',()=>{
    const family=plan.family==='S'?'strict':'transitional';
    const label=plan.family==='S'?'Strict':'Transitional';
    const iso2026=readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
    const entries=readOoxmlArchive(input[1]);
    const scenarios=JSON.parse(readFileSync(join(out,id+'-probes.json')));
    const evidence={};
    for(const [carrier,probes] of Object.entries(scenarios)){
      evidence[carrier]=probes.map(({xml,valid},caseIndex)=>{
        entries.set(plan.part,Buffer.from(xml));
        const path=plan.part;
        const diagnostics=[{}, {iso2026}].map((options,i)=>{
          const result=validateOoxmlSchema(entries,[{path,contentType:'application/xml'}],family,undefined,options);
          assert.equal(result.checkedParts,1);
          assert.equal(result.invalidParts,valid[i]?0:1,carrier+' #'+caseIndex+' edition '+i+' '+JSON.stringify(result.issues.slice(0,1)));
          if(!valid[i])assert.ok(result.issues.some(issue=>issue.part===path&&issue.xpath));
          return result.issues[0]?.xpath??null;
        });
        return {hash:sha(xml),diagnostics};
      });
    }
    writeFileSync(join(out,id+'-results-schema.json'),JSON.stringify(evidence)+'\n');
  });
}

async function graphicReport(doc,plan,variant){
  const reports=[];
  for(const edition of ['ecma-2016','iso-2026']){
    const report=await doc.validateSchema({edition,part:plan.part,purpose:'source'});
    assert.equal(report.invalidParts,0);
    const info=report.graphicData;
    assert.equal(info.inspected,24);
    assert.equal(info.skipped,edition==='iso-2026'?13+variant:0);
    const nested=info.samples.filter(s=>s.xpath.includes(':lockedCanvas')&&s.name==='pic');
    assert.equal(nested.length,2);
    assert.ok(nested.every(s=>s.status==='host-schema'&&s.namespace.endsWith('/picture')));
    reports.push({edition,inspected:info.inspected,skipped:info.skipped,nested:nested.map(s=>s.xpath)});
  }
  return reports;
}
async function nestedUnknown(input,plan){
  const entries=readOoxmlArchive(input);
  const xml=Buffer.from(entries.get(plan.part)).toString();
  const start=xml.indexOf(':lockedCanvas');
  assert.ok(start>0);
  const nested=xml.indexOf('<a:graphicData',start);
  const end=xml.indexOf('</a:graphicData>',nested);
  assert.ok(nested>start&&end>nested);
  writeArchiveText(entries,plan.part,xml.slice(0,xml.indexOf('>',nested)+1)
    +'<v:custom xmlns:v="urn:locked-test"/>'+xml.slice(end));
  const doc=open(plan.name,writeOoxmlArchive(entries));
  try{
    const results=[];
    for(const edition of ['ecma-2016','iso-2026']){
      const report=await doc.validateSchema({edition,part:plan.part,purpose:'source'});
      const hit=report.graphicData.samples.find(s=>s.namespace==='urn:locked-test');
      assert.ok(hit.xpath.includes(':lockedCanvas'));
      assert.equal(hit.status,edition==='iso-2026'?'skipped':'undeclared');
      assert.equal(report.invalidParts,edition==='iso-2026'?0:1);
      results.push({edition,status:hit.status,xpath:hit.xpath});
    }
    return results;
  }finally{doc.close()}
}

function checkGraphic(slide,variant){
  for(const base of [700,800]){
    const revision=base===700&&!variant?'Prior':'New';
    for(let i=0;i<11;i++){
      const frame=slide.elements.find(s=>s.id===String(base+i));
      assert.equal(frame.name,revision+' '+(base+i));
      if (i === 0) {
        assert.equal(frame.type, 'image');
        assert.equal(frame.relationshipId, 'rIdPicture');
        assert.equal(frame.mimeType, 'image/png');
        assert.ok(frame.resourceId);
        assert.ok(frame.graphicPicture);
      } else if (i < 3) {
        assert.equal(frame.type, 'graphic');
        assert.deepEqual(frame.relationshipIds, ['rIdPicture']);
      }
      if(i===10)assert.equal(frame.rows[1].cells[0].text,revision+'1');
    }
  }
  return {part:slide.partPath,variant};
}
