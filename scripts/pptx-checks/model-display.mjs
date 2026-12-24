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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { buildId, documentSamples, installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { session } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, writeCopy } from './support/native-edits.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { fixtures, sample, output: out } = documentSamples('pptx','model-display');
const { createPptxDocumentSession: open } = await session();
const { readOoxmlArchive, writeOoxmlArchive, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
// Offline fixtures pinned to the presentation catalog. Linked model URLs
// are retained as metadata and are never opened.
const records = [
  { id:'P040', count:4, name:'comparison-81-reusable-survey-prism-duplicated.pptx',
    hash:'70e22a2070e311f3dfda44971920374865fbaedffd9d71cd3b80e5dc5bb52c70' },
  { id:'P126', count:2, name:'pptx-81-reusable-survey-prism-model.pptx',
    hash:'ccf10a036d1f9bcd46454c4ce33a59faa79c437d7c03bf8e1a759b88b3411980' },
  { id:'P158', count:2, name:'regressions/pptx-107-native-model-sources.pptx',
    hash:'9be83ca808455d791e4929a053ade737e87f2561aa3a18ac4a200ac35b428f4f' },
  { id:'P256', count:1, name:'vendor-interop/powerpoint/model3d.pptx',
    hash:'884b12975c2dfa93c1d2dcd6f10b1ade5a47214ed706d71a271d50816a59fd24' },
];

function snapshot(doc) {
  return doc.ast().presentation.slides.flatMap(page => (page.models3d ?? []).map(model => {
    for (const shapeId of [model.primaryDrawingId, model.drawingId]) {
      const selector = {scope:'model3d', slideId:page.id, shapeId};
      const {models} = doc.preview({view:'pptx-agent-ast',selector}).pptx;
      assert.equal(models.total,1);
      const [projection] = models.items;
      assert.equal(projection.placement,'paired-frame');
      assert.equal(projection.fallback.shapeId,model.drawingId);
      assert.equal(projection.fallback.editsAffectModelData,false);
      assert.deepEqual(projection.display,model.display);
      assert.deepEqual(projection.sources,model.sources);
    }
    return {page:page.id, owner:page.partPath, ...model};
  }));
}
const camera=(slideId,shapeId,fieldOfView)=>({kind:'presentation.setObject3d',slideId,shapeId,
  aspect:'modelCamera',settings:{fieldOfView}});

for(const record of records) test(record.id+' native camera, geometry scale, lighting and poster',()=>{
  const { id, name } = record;
  const bytes=sample(name);
  assert.equal(sha(bytes),record.hash);
  const entries=readOoxmlArchive(bytes);
  const doc=open(name,bytes);
  try{
    const prior=snapshot(doc);
    assert.equal(prior.length,record.count);
    const [target]=prior;
    for(const m of prior){
      assert.ok(m.pairedDrawing&&m.raster.resourceId);
      assert.equal(sha(doc.readPreviewResource(m.raster.resourceId).bytes),sha(entries.get(m.raster.partPath)));
      if(m.sources.embedded){
        assert.ok(m.sources.embedded.validRelationship);
        assert.equal(sha(doc.readPreviewResource(m.resourceId).bytes),sha(entries.get(m.partPath)));
      }
      if(m.sources.linked)assert.ok(m.sources.linked.validRelationship);
      if(!m.sources.embedded)rejectEdit(doc,camera(m.page,m.drawingId,35),/embedded perspective/u);
    }
    const fov=Number(target.display.camera.perspective.fov)===3795000?51:63.25;
    const before=doc.ast();
    const locked=id==='P256';
    if (locked) {
      assert.equal(target.display.lighting.filter(x=>x.kind==='ptLight').length,3);
      rejectEdit(doc,camera(target.page,target.drawingId,fov),/camera is locked/u);
    } else {
      rejectEdit(doc,camera(target.page,target.drawingId,180),/fieldOfView/u);
    }
    assert.strictEqual(doc.ast(),before);
    const command=locked ? {kind:'presentation.setSlideHidden',slideId:target.page,hidden:true} : camera(target.page,target.drawingId,fov);
    applyWithHistory(doc,command);
    const expected=structuredClone(prior);
    if(!locked)expected[0].display.camera.perspective.fov=String(fov*60000);
    assert.deepEqual(snapshot(doc),expected);
    const writes=[];
    for(const archiveMode of archiveModes){
      const file=id+'-'+archiveMode+'.pptx',saved=join(out,file);
      const payload=writeCopy(doc,saved,archiveMode,target.owner),archive=readOoxmlArchive(payload);
      const cold=open(saved,payload);
      try{
        assert.deepEqual(snapshot(cold),expected);
        for(const [part,bytes] of entries)if(part!==target.owner)assert.deepEqual(archive.get(part),bytes,part);
        writes.push({file,sha256:sha(payload)});
      }finally{cold.close()}
    }
    writeFileSync(join(out,id+'.json'),JSON.stringify({build:buildId(),id,name:record.name,sha256:record.hash,prior,command,writes})+'\n');
    assert.equal(sha(sample(name)),record.hash);
  }finally{doc.close()}
});

test('orthographic ratios and point, spot and directional lighting remain distinct',()=>{
  const source=records.find(r=>r.id==='P126');
  const entries=readOoxmlArchive(sample(source.name));
  const owner='ppt/slides/slide1.xml';
  const edited=Buffer.from(entries.get(owner)).toString()
    .replace(/<am3d:perspective[^>]+\/>/u,'<am3d:orthographic><am3d:sz n="4" d="5"/></am3d:orthographic>')
    .replace('</am3d:ambientLight>','</am3d:ambientLight>'+
      '<am3d:spotLight enabled="0" rad="6" spotAng="900000"><am3d:clr><a:srgbClr val="F1F2F3"/></am3d:clr>'+
      '<am3d:intensity n="9" d="4"/><am3d:pos x="7" y="3" z="4"/><am3d:lookAt x="0" y="0" z="1"/></am3d:spotLight>'+
      '<am3d:dirLight angularRad="400"><am3d:clr><a:schemeClr val="accent2"/></am3d:clr>'+
      '<am3d:illuminance n="2" d="3"/><am3d:pos x="1" y="2" z="3"/><am3d:lookAt x="0" y="2" z="1"/></am3d:dirLight>');
  writeArchiveText(entries,owner,edited);
  const doc=open(source.name,writeOoxmlArchive(entries));
  try{
    const expected=snapshot(doc);
    const [target]=expected;
    // The JSON view supplied to the Agent carries only the fields present
    // for this light type. Cold comparisons below keep the full AST.
    const selector={scope:'model3d',slideId:target.page,shapeId:target.drawingId};
    const {display}=JSON.parse(JSON.stringify(doc.preview({view:'pptx-agent-ast',selector}))).pptx.models.items[0];
    assert.deepEqual(display.camera.orthographic.size,{n:'4',d:'5'});
    assert.deepEqual(display.lighting[1],{kind:'spotLight',enabled:'0',rad:'6',spotAng:'900000',
      color:{kind:'srgbClr',val:'F1F2F3'},intensity:{n:'9',d:'4'},position:{x:'7',y:'3',z:'4'},lookAt:{x:'0',y:'0',z:'1'}});
    assert.deepEqual(display.lighting[2],{kind:'dirLight',angularRad:'400',color:{kind:'schemeClr',val:'accent2'},
      illuminance:{n:'2',d:'3'},position:{x:'1',y:'2',z:'3'},lookAt:{x:'0',y:'2',z:'1'}});
    rejectEdit(doc,camera(target.page,target.drawingId,61),/embedded perspective/u);
    const page=doc.ast().presentation.slides[0];
    applyWithHistory(doc,{kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden});
    assert.deepEqual(snapshot(doc),expected);
    for(const archiveMode of archiveModes) {
      const path=join(out,'orthographic-'+archiveMode+'.pptx');
      const saved=writeCopy(doc,path,archiveMode,owner);
      const cold=open(path,saved);
      try {
        assert.deepEqual(snapshot(cold),expected);
        assert.equal(cold.ast().presentation.slides[0].hidden,!page.hidden);
      } finally {cold.close()}
    }
  }finally{doc.close()}
});

test('model and preview relationships in all original and saved packages', () => {
  verifyParts('model-display-parts',[fixtures,out],{schemas:false});
});
