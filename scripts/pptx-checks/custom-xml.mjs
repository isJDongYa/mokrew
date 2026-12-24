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
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, editions, rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('custom-xml');
const { createPptxDocumentSession: open } = await runtime();
const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readOoxmlArchive, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const json = name => JSON.parse(readFileSync(join(out,name+'.json')));
const bytes = name => readFileSync(join(out,name+'.pptx'));
const doc = name => open(name+'.pptx',bytes(name));
const deck=d=>d.ast().presentation;
const items=d=>deck(d).package.customXml;
const imported=d=>items(d).filter(item=>item.partPath.includes('-import'));
const command=(item,role,index,field,value)=>({kind:'presentation.setCustomXmlMetadata',partPath:item.partPath,role,index,field,value});
const prefix='customXml/';
function assertLinks(d,number,changed=false) {
  const extra=imported(d);
  if (!number) return assert.equal(extra.length,0);
  const entry=extra.find(item=>item.itemId);
  assert.ok(entry.propertiesPart.includes('-import'));
  assert.equal(entry.schemas[1],changed?'urn:after&two':'urn:metadata');
  const library=extra.find(item=>item.library).library;
  assert.equal(library[1].uri,changed?'urn:local':'');
  assert.equal(library[2].schemaLocation,'https://example.invalid/data.xsd');
  assert.equal(library[2].uri,changed?'urn:after&two':'urn:metadata');
  assert.match(library[0].manifestLocation,/-import\d+\.xml$/u);
  assert.match(library[0].schemaLocation,/-import\d+\.xsd$/u);
  const metrics=extra.find(item=>item.characteristics).characteristics;
  assert.deepEqual(metrics.map(item=>item.relation),changed?['le','gt','lt','eq','ge']:['ge','le','gt','lt','eq']);
  const over=d.preview({view:'pptx-agent-ast',selector:{scope:'overview',detail:true,limit:100}}).pptx.customXmlMetadata;
  assert.ok(!JSON.stringify(over).includes('urn:after'));
  assert.deepEqual(over.items.find(item=>item.partPath===extra.find(e=>e.characteristics).partPath).relations,metrics.map(m=>m.relation));
  for (const page of deck(d).slides.slice(0,number)) {
    assert.deepEqual(page.customerData.slice(0,6),Array.from({length:6},(_,i)=>'rAuxiliary'+i));
    assert.ok(entry.owners.includes(page.partPath));
  }
}
const inputs = {
  P222: 'pptx-strict-schema-language-reference.pptx',
  P223: 'pptx-transitional-shared-property-owners.pptx',
};
for (const [tag, file] of Object.entries(inputs)) {
  const source = sample('regressions/xsd-shared-properties/'+file);
  writeFileSync(join(out,tag+'-conflict.pptx'),source);
}
verifyParts('custom-xml-parts',['plan',out]);
for (const [tag, file] of Object.entries(inputs)) {
  const {metadata,probes}=json(tag+'-plan');
  assert.equal(metadata.sha256,sha(sample('regressions/xsd-shared-properties/'+file)));
  assert.equal(probes.length,51);
  const source=bytes(tag+'-source'),target=bytes(tag+'-target');
  const transfer={kind:'presentation.importSlides',theme:'destination',slideNumbers:[1,2],position:0,dataBase64:source.toString('base64')};
  await test('CX/CS/AC '+tag+' original relationship hosts, default fields, malformed probes',async()=>{
    const original=readOoxmlArchive(source);
    const evidence=[];
    for (const {xml,...probe} of probes) {
      const edited=new Map(original);
      writeArchiveText(edited,probe.part,xml);
      const checks=[];
      for (const edition of editions) {
        const report=await validatePptxSchema(edited,{part:probe.part,edition},undefined,original);
        assert.equal(report.invalidParts===0,probe.valid,probe.id+' '+probe.label+' '+JSON.stringify(report.issues.slice(0,1)));
        assert.equal(report.checkedParts,1);
        assert.equal(report.origins.inherited,0);
        assert.equal(report.origins.introduced,report.issueCount);
        checks.push({edition,checked:report.schemas[probe.part],issues:report.issueCount,location:report.issues[0]?.xpath});
      }
      evidence.push({...probe,checks});
    }
    writeFileSync(join(out,tag+'-checked.json'),JSON.stringify(evidence));
  });
  await test('DR-16 '+tag+' preserve two owners, remap library, reject conflicts, collect orphans',async()=>{
    const d=doc(tag+'-target'), conflict=doc(tag+'-conflict'), donor=doc(tag+'-source');
    const base=readOoxmlArchive(target);
    const trace=[];
    async function step(label,command,number,changed) {
      const receipt=applyWithHistory(d,command);
      assertLinks(d,number,changed);
      const touched=receipt.changedParts.filter(p=>p.startsWith(prefix));
      if (label==='adjacent') assert.equal(touched.length,0);
      if (label==='metadata') assert.equal(touched.length,3);
      for (const archiveMode of archiveModes) {
        const name=tag+'-'+label+'-'+archiveMode;
        const checks=[];
        for (const edition of editions) {
          const report=await d.validateSchema({purpose:'delivery',edition,archiveMode});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,3)));
          checks.push({edition,parts:report.checkedParts,sha256:report.sha256});
        }
        const output=writeCopy(d,join(out,name+'.pptx'),archiveMode);
        assert.ok(checks.every(item=>item.sha256===sha(output)));
        const reopened=doc(name);
        const copy=readOoxmlArchive(bytes(name));
        try {
          assertLinks(reopened,number,changed);
          if (label!=='duplicate') assert.deepEqual(items(reopened),items(d));
          for(const [p,content] of base) if (p.startsWith(prefix)) assert.deepEqual(copy.get(p),content);
          if (!number) assert.ok(!Array.from(copy.keys()).some(p=>p.startsWith(prefix)&&p.includes('-import')));
        } finally {reopened.close()}
        trace.push({name,label,archiveMode,owners:number,metadataEdited:changed,sha256:sha(output),checks,touched});
      }
    }
    try {
      rejectEdit(conflict,transfer,/ID 冲突/u);
      assert.equal(sha(conflict.serialize()),sha(bytes(tag+'-conflict')));
      assert.equal((await donor.validateSchema({purpose:'delivery'})).invalidParts,0);
      await step('import',transfer,2,false);
      rejectEdit(d,transfer,/ID 冲突/u);
      const [first]=deck(d).slides;
      const current=imported(d);
      const store=current.find(item=>item.itemId);
      const library=current.find(item=>item.library);
      const metrics=current.find(item=>item.characteristics);
      const commands=[
        command(store,'schemaReference',1,'uri','urn:after&two'),
        command(library,'schemaLibrary',1,'uri','urn:local'),
        command(library,'schemaLibrary',2,'uri','urn:after&two'),
        ...['le','gt','lt','eq','ge'].map((op,index)=>command(metrics,'characteristic',index,'relation',op)),
      ];
      for(const bad of [command(library,'schemaLibrary',0,'manifestLocation','../file'),command(store,'schemaReference',0,'itemID','new'),
        command(metrics,'characteristic',0,'relation','ne'),command(store,'schemaReference',500,'uri','bad')]) rejectEdit(d,bad,/无效/u);
      await step('metadata',{kind:'document.batch',commands},2,true);
      await step('adjacent',{kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden},2,true);
      await step('duplicate',{kind:'presentation.duplicateSlide',slideId:first.id,position:0},3,true);
      for(const [i,label] of ['unduplicate','shared','removed'].entries()){
        await step(label,{kind:'presentation.deleteSlide',slideId:deck(d).slides[0].id},2-i,true);
      }
      assert.equal(sha(source),sha(bytes(tag+'-source')));
      writeFileSync(join(out,tag+'-trace.json'),JSON.stringify({build,metadata,source:sha(source),target:sha(target),trace}));
    } finally { d.close();conflict.close();donor.close() }
  });
}
verifyParts('custom-xml-parts',['verify',out]);
