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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { applyWithHistory as change } from './pptx-checks/support/native-edits.mjs';
import { checkCatalogImports } from './pptx-checks/support/catalog-imports.mjs';
import { donors, open, readOoxmlArchive, validateOoxmlSchema, verifyWrites } from './pptx-checks/support/declaration-imports.mjs';

const { writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const chart=slide=>slide.elements.find(s=>s.type==='chart');

function check(slide,variant){
  const shape=chart(slide);
  const {partPath:part,relationshipId,anchors}=shape.userShapes;
  assert.equal(relationshipId,'rChartDrawing');
  assert.equal(anchors.length,6);
  assert.deepEqual(anchors.slice(0,4).map(a=>a.element.kind),['sp','cxnSp','pic','graphicFrame']);
  assert.deepEqual(anchors[0].from,{x:0.1,y:0.12});
  assert.deepEqual(anchors[0].to,{x:0.35,y:0.23});
  for(const [index,v] of [variant,1].entries()){
    const {kind,from,width,height,element}=anchors[4+index];
    const base=100*(1+index);
    assert.equal(kind,'absSizeAnchor');
    assert.deepEqual(from,{x:v,y:1-v});
    assert.equal(width,350000+v*50000);
    assert.equal(height,450000-v*50000);
    assert.equal(element.kind,'grpSp');
    assert.equal(element.id,String(base));
    assert.equal(element.name,'Anchor '+(base+v));
    assert.deepEqual(element.members.map(m=>m.kind),['sp','cxnSp','pic','graphicFrame','grpSp']);
    assert.deepEqual(element.members.map(m=>m.id),[1,2,3,4,5].map(i=>String(i+base)));
    assert.equal(element.members.at(-1).members[0].id,String(base+6));
  }
  return {owner:slide.partPath,chart:shape.partPath,part,variant};
}

function save(out, doc, plan, label, expected) {
  return verifyWrites(out, doc, plan, label, slides => {
    if (label === 'adjacent') assert.equal(slides[1].hidden, doc.ast().presentation.slides[1].hidden);
    return expected.map(([index, variant]) => check(slides[index], variant));
  });
}

function probes(out,plan,entries){
  const family=plan.family==='S'?'strict':'transitional';
  const label=plan.family==='S'?'Strict':'Transitional';
  const iso2026=readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
  const scenarios=JSON.parse(readFileSync(join(out,plan.id+'-probes.json')));
  const evidence={};
  const path=plan.part;
  for(const [carrier,tests] of Object.entries(scenarios)){
    evidence[carrier]=tests.map(({xml,valid},caseIndex)=>{
      entries.set(path,Buffer.from(xml));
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
  return evidence;
}

checkCatalogImports('chart-anchors', ['P192', 'P193'], 'chart-anchor-parts', (out, plan, original) => {
  const {id} = plan;
  assert.equal(sha(original),plan.original);
  const input=donors(plan,out);
  const [control,source]=input.map(b=>open(plan.name,b));
  try{
    const slides=source.ast().presentation.slides;
    const first=check(slides[0],1);
    assert.equal(first.part,plan.part);
    check(control.ast().presentation.slides[0],0);
    const bad=[
      [first.chart,'rChartDrawing','other'],
      [first.part,'<cdr:x>1</cdr:x>','<cdr:x>-0.0001</cdr:x>'],
      [first.part,'<cdr:x>1</cdr:x>','<cdr:x>1.0001</cdr:x>'],
      [first.part,'cy="400000"','cy="27273042316901"'],
      [first.part,'cy="400000"','cy="0x1"'],
      [first.part,'/chartDrawing','/unknownDrawing'],
      ['[Content_Types].xml','chartshapes+xml','shape+xml'],
      ['ppt/charts/relationship/_rels/chart.xml.rels','/chartUserShapes','/unrelatedDrawing'],
    ];
    for(const [path,key,replacement] of bad){
      const entries=readOoxmlArchive(input[1]);
      const orig=Buffer.from(entries.get(path)).toString();
      const mutated=orig.replace(key,replacement);
      assert.notEqual(orig,mutated,key);
      entries.set(path,Buffer.from(mutated));
      const broken=open(plan.name,writeOoxmlArchive(entries));
      try{
        const actual=chart(broken.ast().presentation.slides[0]).userShapes;
        if(key==='cy="400000"'||key.startsWith('<cdr:x>')){
          assert.equal(actual.anchors.length,5);
          assert.equal(actual.anchors.at(-1).element.id,'200');
        }else if(key==='/chartDrawing')assert.equal(actual.anchors.length,0);
        else assert.equal(actual,undefined);
      }finally{broken.close()}
    }
    const results={id,negative:bad,probes:probes(out,plan,readOoxmlArchive(input[1]))};
    change(source,{kind:'presentation.setSlideHidden',slideId:slides[1].id,hidden:!slides[1].hidden});
    results.adjacent=save(out,source,plan,'adjacent',[[0,1]]);
    change(control,{kind:'presentation.importSlides',theme:'source',position:slides.length,
      slideNumbers:[1],dataBase64:input[1].toString('base64')});
    check(control.ast().presentation.slides[slides.length],1);
    results.imports=save(out,control,plan,'import',[[0,0],[slides.length,1]]);
    return results;
  }finally{control.close();source.close()}
});
