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
// Exercise inert VML in preserved and imported slides. No referenced URLs or
// controls are activated, including the wrong-type relationship probe.
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, writeFileSync, readdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { applyWithHistory, archiveModes, editions, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the directory containing 源包与编译.json and 规范条款与值域.json');
const assets=resolve(process.argv[2]);
const { output, fixtures, sample }=documentSamples('pptx','vml-declarations');
const root=mkdtempSync(join(output,'run-'));
const { validatePptxSchema }=await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readArchiveText,writeArchiveText }=await installed('document/dist/opc/opc/package.js');
const json=(dir,name)=>JSON.parse(readFileSync(join(dir,name+'.json')));
const record=(dir,name,value)=>writeFileSync(join(dir,name+'.json'),JSON.stringify(value)+'\n');
const independent=mode=>verifyParts('vml-parts',[mode,assets,fixtures,root]);
const originals=json(assets,'源包与编译').records.filter(row=>row.inc);
assert.equal(originals.length,246);
for (const { name,hash } of originals) assert.equal(sha(sample(name)),hash);
independent('plan');
const corpus=json(root,'index');
assert.equal(corpus.files.length,27);
const frozen=row=>{
  const bytes=sample(row.source);
  assert.equal(sha(bytes),row.sha256);
  return bytes;
};

async function inspect(doc,part) {
  const reports=[];
  for (const edition of editions) {
    const data=await doc.validateSchema({part,edition,purpose:'source'});
    assert.equal(data.invalidParts,0,JSON.stringify(data.issues.slice(0,2)));
    assert.equal(data.checkedParts,1);
    assert.deepEqual(data.checked,[part]);
    assert.equal(data.vml.checkedParts,1);
    assert.ok(data.vml.roots>0);
    assert.ok(data.vml.samples[0].schemaFiles.includes('vml-main.xsd'));
    reports.push({edition,...data.vml.samples[0]});
  }
  return reports;
}

function visibleDrawing(slide,part) {
  return slide.legacy?.drawings?.find(row=>row.partPath===part);
}

async function saves(out,doc,label,part,drawing,check) {
  const writes=[];
  for (const archiveMode of archiveModes) {
    const filename=label+'-'+archiveMode+'.pptx',file=join(out,filename);
    const data=writeCopy(doc,file,archiveMode);
    const entries=readOoxmlArchive(data);
    assert.equal(sha(entries.get(part)),drawing);
    const cold=open(file,data);
    try {
      check(cold.ast().presentation.slides,entries);
      const reports=await inspect(cold,part);
      writes.push({filename,sha256:sha(data),part,reports});
    } finally { cold.close(); }
  }
  return writes;
}

async function preserve(out,row,bytes,mode) {
  const name=mode+'-'+row.id;
  const doc=open(name+'.pptx',bytes);
  try {
    const pages=doc.ast().presentation.slides;
    const page=pages.find(s=>visibleDrawing(s,row.part))??pages[0];
    const reports=await inspect(doc,row.part);
    const command={kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
    applyWithHistory(doc,command);
    const writes=await saves(out,doc,name,row.part,row.drawing,slides=>{
      const saved=slides.find(s=>s.id===page.id);
      assert.equal(saved.hidden,command.hidden);
      assert.deepEqual(visibleDrawing(saved,row.part),visibleDrawing(page,row.part));
    });
    record(out,name+'-results',{part:row.part,sha256:sha(bytes),drawing:row.drawing,command,reports,writes});
  } finally { doc.close(); }
}

for (const row of corpus.files) test('VML source '+row.id,()=>preserve(root,row,frozen(row),'source'));
for (const out of [root,join(root,'shared')]) {
  const group=out===root?'declarations':'shared';
  const plans=readdirSync(out).filter(p=>/^P\d{3}\.json$/u.test(p)).sort();
  assert.equal(plans.length,out===root?8:1);
  for (const path of plans) {
    const {anchor,probes,files}=json(out,path.slice(0,-5));
    const first=readFileSync(join(out,files[0].file));
    const {id,part}=anchor;
    test('VML '+group+' '+id,async()=>{
      const entries=readOoxmlArchive(first),checks=[];
      const rel=part.replace(/([^/]+)$/u,'_rels/$1.rels');
      const links=readArchiveText(entries,rel);
      assert.ok(!links.includes('rWrongKind'));
      const extra='<Relationship xmlns="http://schemas.openxmlformats.org/package/2006/relationships" '
        +'Id="rWrongKind" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        +'TargetMode="External" Target="https://example.invalid/unused"/>';
      const amended=links.replace(/<\/(?:\w+:)?Relationships>/u,extra+'$&');
      assert.notEqual(amended,links);
      writeArchiveText(entries,rel,amended);
      for (const {xml,...probe} of probes) {
        assert.equal(sha(xml),probe.sha256);
        writeArchiveText(entries,part,xml);
        const reports=[];
        for (const edition of editions) {
          const result=await validatePptxSchema(entries,{part,edition});
          const valid=result.invalidParts===0;
          const issue=result.issues[0];
          const fields={edition,valid,...(issue?{xpath:issue.xpath,code:issue.code,detail:issue.detail}:{})};
          reports.push(fields);
          assert.equal(valid,probe.valid,JSON.stringify({probe,fields}));
          if (!valid) {
            assert.ok(issue.xpath?.startsWith('/xml/'),JSON.stringify({probe,fields}));
            assert.ok(issue.code.startsWith('vml-'));
          }
        }
        checks.push({...probe,reports});
      }
      record(out,id+'-probes',checks);
    });
    for (const item of files) test('VML donor '+item.file,async()=>{
      const data=readFileSync(join(out,item.file)), label=item.file.slice(0,-5);
      assert.equal(sha(data),item.digest);
      await preserve(out,{id:label,part,drawing:item.drawing},data,'preserve');
      const donor=open(item.file,data);
      const doc=open(anchor.source,frozen(anchor));
      const result={id,file:item.file};
      try {
        const pages=donor.ast().presentation.slides;
        const number=pages.findIndex(row=>visibleDrawing(row,part))+1;
        assert.ok(number>0);
        const source=visibleDrawing(pages[number-1],part);
        const previous=doc.ast();
        const position=previous.presentation.slides.length;
        const command={kind:'presentation.importSlides',position,slideNumbers:[number],theme:'source'};
        result.command=command;
        applyWithHistory(doc,{...command,dataBase64:data.toString('base64')});
        const copy=doc.ast().presentation.slides[position].legacy.drawings[0];
        assert.notEqual(copy.partPath,part);
        assert.equal(copy.shapes.length,source.shapes.length);
        result.writes=await saves(out,doc,'import-'+label,copy.partPath,item.drawing,(slides,entries)=>{
          assert.equal(sha(entries.get(part)),anchor.drawing);
          assert.deepEqual(visibleDrawing(slides[position],copy.partPath),copy);
        });
      } finally {donor.close();doc.close()}
      record(out,'import-'+label+'-results',result);
    });
  }
}

test('VML validate declarations, supplemental fields, relationship targets and all persisted parts',()=>{
  independent('verify');
  for (const { name } of originals) sample(name);
  writeFileSync(join(root,'build.sha256'),buildId()+'\n');
});
