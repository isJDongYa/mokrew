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
import * as cryptography from 'node:crypto';
import { basename, join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { installed } from '../../document-check.mjs';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';
import { editions } from './native-edits.mjs';
import { session } from './deck.mjs';

const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { decryptOfficeOpenXmlPackage, inspectOfficeCompoundContainer } = await installed('document/dist/opc/ooxml/encryption.js');

const { createPptxDocumentSession:open }=await session();

function sessionParent(log,folder,name,bytes,sample) {
  const hash = sha(bytes);
  const event = log.findIndex(item => item.artifact===name);
  // Resolve identical outputs on either side of a save by looking only at prior events.
  if (event>=0) assert.equal(log[event].hash,hash);
  if (name==='pptx-39-recovered-exact-legacy-signature.pptx') {
    // This evidence is an exact recovery copy. The script explicitly compares it
    // with the original signed bytes and skips the compiler.
    const file = 'pptx-39-signed-dispatch-register.pptx';
    assert.deepEqual(bytes,sample(file));
    assert.ok(event>=0);
    return { file, commands:['document.save:pptx-backup'], before:bytes };
  }
  const matches = log.slice(0,event<0 ? undefined : event).filter(row=>row.hash===hash && row.parent);
  assert.ok(matches.length>0,name);
  if (event<0) assert.equal(new Set(matches.map(row=>JSON.stringify(row))).size,1,name);
  const { parent, file, commands, fallback } = matches.at(-1);
  assert.equal(fallback,false,name);
  const before = readFileSync(join(folder,'parents',parent+'.pptx'));
  assert.equal(sha(before),parent);
  if (name==='pptx-36-second-concurrent-save.pptx') {
    // In this test the same open session writes twice. Before the second publish
    // the earlier commit is on disk, while the original source is held in memory.
    const first = 'pptx-36-first-concurrent-save.pptx';
    const intermediate = readFileSync(join(folder,first));
    const direct = sessionParent(log,folder,first,intermediate,sample);
    assert.deepEqual(direct.before,before);
    assert.deepEqual(commands,[...direct.commands,'presentation.replaceText']);
    return { file:first, commands:commands.slice(direct.commands.length), before:intermediate, opening:parent };
  }
  const previousSave = log.slice(0,log.indexOf(matches.at(-1))).findLast(row=>row.hash===parent && row.parent && row.hash!==row.parent);
  const prior = previousSave && { from:previousSave.parent, file:previousSave.file,commands:previousSave.commands };
  if (prior) {
    const first = readFileSync(join(folder,'parents',prior.from+'.pptx'));
    assert.equal(sha(first),prior.from);
  }
  return { before,file,commands,prior };
}

async function compare(record,prior,before,after) {
  const parent=readOoxmlArchive(before);
  const saved=readOoxmlArchive(after);
  const modified=[...new Set([...parent.keys(),...saved.keys()])].filter(key=>{
    const previous=parent.get(key),current=saved.get(key);
    return !previous||!current||sha(previous)!==sha(current);
  });
  if(record.path==='legacy/pptx-23-embedded-picture.pptx'){
    // E187 now shares the existing binary. Check exactly the two changed
    // owner parts and resolve the new image through a cold AST.
    const image='ppt/media/image5.png';
    const owner=['ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide1.xml'];
    assert.deepEqual(prior.changes.slice().sort(),['ppt/media/image1.png',...owner]);
    assert.deepEqual(modified.sort(),owner);
    assert.deepEqual(saved.get(image),parent.get(image));
    const cold=open(basename(record.path),after);
    try {
      const picture=cold.ast().presentation.slides[0].elements.find(shape=>shape.name==='Alternative pressure diagram');
      assert.equal(picture.resourceId,image);
      assert.equal(Buffer.compare(cold.readPreviewResource(image).bytes,parent.get(image)),0);
      record.reused=image;
    } finally { cold.close(); }
  }else assert.deepEqual(modified.sort(),prior.changes.slice().sort(),record.path);
  assert.deepEqual(record.commands,prior.commands,record.path);
  assert.equal(record.file,prior.file,record.path);
  record.parent=sha(before);
  record.changes=modified;
  record.diagnostics=[];
  for(const { part,edition,issues,origins } of prior.diagnostics){
    const observed=await validatePptxSchema(saved,{edition,part},undefined,parent);
    assert.equal(observed.issueCount,observed.issues.length);
    assert.equal(observed.origins.unclassified,0);
    assert.deepEqual(observed.origins,origins,record.path+' '+edition+' '+part);
    // The historical artifact is a JSON receipt. Compare the entire current
    // wire representation, including positions, detail and ownership.
    assert.deepEqual(JSON.parse(JSON.stringify(observed.issues)),issues,record.path+' '+edition+' '+part);
    record.diagnostics.push({part,edition,issues:observed.issues,origins:observed.origins});
  }
  assert.deepEqual([...new Set(record.diagnostics.map(d=>d.edition))].sort(),editions);
}

function decode(bytes,method) {
  assert.equal(inspectOfficeCompoundContainer(bytes).method,method);
  return decryptOfficeOpenXmlPackage(bytes,{password:'Fictitious-Dispatch-39',cryptography});
}

// The archived list supplies diagnostic expectations. Physical checks concern
// the 58 affected ZIPs, two encrypted saves and their current direct inputs.
export async function verifyRegressionParents(run,tasks,receipts,support,sample) {
  const archived=JSON.parse(readFileSync(join(support,'standard-regression-diagnostics.json')));
  const entries=[...archived.files,...archived.encrypted];
  const catalog=new Map(receipts.map(row=>[row.path,row]));
  assert.equal(catalog.size,363);
  assert.equal(archived.entries,catalog.size);
  assert.equal(entries.length,60);
  assert.equal(archived.clear.length,303);
  for(const row of [...entries,...archived.clear]) assert.equal(row.hash,catalog.get(row.path).hash,row.path);
  const files=[];
  for(const task of tasks){
    const folder=join(run,task.name);
    const out=task.name==='source-inspection'?join(folder,'pptx-source-inspection'):folder;
    const log=readFileSync(join(folder,'parents/parents.jsonl'),'utf8').trim().split('\n').map(line=>JSON.parse(line));
    for(const item of task.files){
      const history=entries.find(entry=>entry.path===item.path);
      const row=catalog.get(item.path);
      const name=basename(item.path);
      const bytes=readFileSync(join(out,name));
      assert.equal(sha(bytes),item.sha256);
      const record={...item,group:task.name};
      if(row.fail){
        const [,method]=/^pptx-39-(agile|standard)-reopened\.pptx$/u.exec(name);
        record.file='comparison-39-'+method+'-dispatch-vault.pptx';
        const original=sample(record.file);
        assert.equal(sha(original),history.containerParent);
        const plain=decode(bytes,'agile'),source=decode(original,method);
        const events=log.filter(event=>event.file===record.file&&event.hash===sha(plain));
        assert.equal(events.length,1);
        assert.equal(events[0].fallback,false);
        assert.equal(events[0].parent,sha(source));
        assert.equal(sha(plain),history.plain);
        writeFileSync(join(folder,'parents',history.plain+'.pptx'),plain);
        Object.assign(record,{method,savedMethod:'agile',plain:sha(plain),commands:events[0].commands});
        await compare(record,history,source,plain);
      }else{
        const {before,...lineage}=sessionParent(log,folder,name,bytes,sample);
        Object.assign(record,lineage);
        const parts=[...new Set(history.diagnostics.map(item=>item.part))];
        assert.deepEqual(parts,row.errors.map(item=>item.part),item.path);
        await compare(record,history,before,bytes);
        assert.equal(Boolean(record.prior),Boolean(history.prior),item.path);
        if(record.prior){
          record.prior.path=record.path+'#prior';
          const earlier=readFileSync(join(folder,'parents',record.prior.from+'.pptx'));
          assert.equal(sha(earlier),history.prior.from);
          await compare(record.prior,history.prior,earlier,before);
        }else if(record.opening) assert.equal(record.opening,history.opening);
        else assert.equal(record.parent,history.parent,record.path);
      }
      files.push(record);
    }
  }
  assert.equal(new Set(files.map(row=>row.path)).size,60);
  const exact=files.filter(row=>row.historical===row.sha256).length;
  const result={files,exact,historicalIndex:archived.entries,controls:archived.clear.length};
  writeFileSync(join(run,'parent-checks.json'),JSON.stringify(result,null,2));
  console.log('Direct parents',files.length,'historical SHA matches',exact,'controls to inspect',archived.clear.length);
}
