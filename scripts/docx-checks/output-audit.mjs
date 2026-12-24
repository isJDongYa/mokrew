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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'output-audit');
// AU-01. Current outputs have exact input provenance. Equal counts, changed
// host nodes, new relationship targets, and mismatched sources are tested.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {outputAudit,diagnosticDifference} from '../docx-output-audit.mjs';

const root=checkFiles.root;
const dir=join(root,'__echoink_document_fixtures__','docx'),out=checkFiles.output;
const name='comparison-31-native-book-fold-reverse.docx',image='docx-72-berth-route.png';
const read=path=>readFileSync(join(dir,path));
const source=read(name),media=read(image);
const digest=data=>createHash('sha256').update(data).digest('hex');
const main='word/document.xml',rels='word/_rels/document.xml.rels';
const report={tree:buildId(),fixture:digest(source),media:digest(media),
  records:[],controls:[]};
if(out)mkdirSync(out,{recursive:true});
after(()=>{
  assert.equal(digest(read(name)),report.fixture);assert.equal(digest(read(image)),report.media);
  if(out)writeFileSync(join(out,'audit.json'),JSON.stringify(report,null,2)+'\n');
});
function patch(edit){
  const parts=unzipSync(source),body=strFromU8(parts[main]),changed=edit(body);
  assert.notEqual(changed,body);
  return zipSync({...parts,[main]:strToU8(changed)},{mtime:new Date(2000,0,1)});
}
const good='<w:pStyle w:val="Heading1"/>',missing='<w:pStyle/>';
const malformed=patch(text=>text.replace(good,missing));
const hostPath='/w:document/w:body/w:p[1]/w:pPr/w:pStyle';
const inputHost=issue=>issue.part===main&&issue.xpath===hostPath&&issue.detail.includes('required but missing');
async function output(label,command,verify){
  const s=open('Q001.docx',malformed),prior=s.state(),original=s.ast();
  const first=original.word.blocks[0];assert.equal(first.id,'word:para:31A00001');
  const audit=outputAudit(),op={...command,paragraphId:first.id};
  const receipt=s.apply(op),edited=s.ast();
  assert.equal(receipt.changed,true);
  assert.ok(s.undo());assert.strictEqual(s.ast(),original);assert.ok(s.redo());assert.strictEqual(s.ast(),edited);
  audit.command(s,op,prior,receipt);
  const current=s.state(),saved=s.save();
  assert.throws(()=>audit.save(s,source,saved,label,current),/Wrong source/u);
  assert.throws(()=>audit.save(s,malformed,saved,label,{...current,revision:999}),/Wrong output revision/u);
  audit.save(s,malformed,saved,label,current);s.close();
  if(out)writeFileSync(join(out,label+'.docx'),saved);
  const data=out?readFileSync(join(out,label+'.docx')):saved;
  const cold=open(label+'.docx',data);
  try{verify(cold)}finally{cold.close()}
  const [record]=await audit.report();
  assert.equal(record.saved,digest(data));assert.equal(record.source,digest(malformed));
  assert.equal(record.commands[0].kind,op.kind);assert.equal(record.commands[0].before,prior.revision);
  assert.equal(record.commands[0].after,current.revision);
  assert.equal(record.added.length,0);
  report.records.push(record);
  return record;
}

test('AU-01 compare an inherited, repaired and removed diagnostic at the exact active paragraph property',async()=>{
  for(const [label,paragraphFormat] of [['unrelated',{alignment:'right'}],['restore',{styleId:'Heading1'}],['remove',{styleId:null}]]){
    const record=await output(label,{kind:'word.setParagraphFormat',paragraphFormat},s=>{
      const p=s.ast().word.blocks[0];
      if(label==='unrelated')assert.equal(p.paragraphFormat.alignment,'right');
      else assert.equal(p.styleId,paragraphFormat.styleId??undefined);
    });
    const changed=record.parts.filter(part=>part.status!=='retained');
    assert.deepEqual(changed.map(part=>part.path),[main]);
    assert.notEqual(changed[0].prior,changed[0].final);
    assert.equal(record.inherited.filter(inputHost).length,Number(label==='unrelated'));
    assert.equal(record.removed.filter(inputHost).length,Number(label!=='unrelated'));
    assert.equal(record.inherited.filter(i=>i.part==='word/settings.xml').length,2);
  }
});
test('AU-01 adding a resource rewrites exactly one relationship without shifting unrelated issues',async()=>{
  const target='word/media/audit.png';
  const record=await output('asset',{kind:'word.insertImage',offset:1,fileName:'audit.png',mimeType:'image/png',
    base64:media.toString('base64'),width:48,height:36},s=>{
    const link=s.ast().container.relationshipSets.find(set=>set.sourcePart===main).relationships.filter(r=>r.resolvedTarget===target);
    assert.equal(link.length,1);
    assert.equal(link[0].targetMode,'Internal');
    assert.ok(s.ast().word.blocks[0].runs.some(run=>run.image?.resourceId===target));
  });
  assert.equal(record.inherited.filter(inputHost).length,1);
  assert.equal(record.removed.length,0);
  const item=record.parts.find(p=>p.path===target);
  assert.equal(item.status,'created');assert.equal(item.final,report.media);
  const links=record.parts.find(p=>p.path===rels);
  assert.equal(links.status,'rewritten');assert.equal(links.links.length,1);
  assert.equal(links.links[0].prior,undefined);assert.ok(links.links[0].final);
});
test('AU-01 equal issue counts do not conceal a new location, host or diagnostic type',async()=>{
  const moved=patch(text=>text.replace('<w:p><w:r><w:rPr><w:b/>','<w:p><w:pPr>'+missing+'</w:pPr><w:r><w:rPr><w:b/>'));
  const replaced=patch(text=>text.replace(good,'<w:pStyle><!--new host--></w:pStyle>'));
  const changed=patch(text=>text.replace(good,'<w:pStyle w:val="Heading1" w:unexpected="x"/>'));
  for(const [label,data] of [['relocated',moved],['replaced',replaced],['different-error',changed]]){
    const result=await diagnosticDifference(malformed,data);
    assert.equal(result.removed.length,1);assert.equal(result.added.length,1);
    const old=result.removed[0],next=result.added[0];
    assert.ok(inputHost(old));assert.equal(next.part,main);
    if(label==='relocated'){
      assert.equal(next.xpath,hostPath.replace('[1]','[2]'));
      assert.equal(next.host.digest,old.host.digest);
    }else{
      assert.equal(next.xpath,old.xpath);
      assert.notEqual(next.host.digest,old.host.digest);
    }
    if(label==='different-error')assert.notEqual(next.detail,old.detail);
    else assert.equal(next.detail,old.detail);
    assert.equal(result.inherited.filter(issue=>issue.part==='word/settings.xml').length,2);
    report.controls.push({label,...result});
  }
});
