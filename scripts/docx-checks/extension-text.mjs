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
import { buildId, installed } from '../document-check.mjs';
// EX-03. Use a blank D133 shell to isolate a section boundary, field scopes
// and a numbered paragraph. Keep the original URIs with nonconventional prefixes.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {extensionText,mode,numbering,targets} from '../docx-extension-text.mjs';
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {sourceName,readSource,main} from '../docx-edition-inputs.mjs';
import {capture,independent,xmlDigest,astDigest} from '../check-docx-compile-inputs.mjs';
import {inspectPart,sha} from '../docx-extension-records.mjs';

const [,,root,iso,out]=process.argv;
assert.ok(root&&iso&&out,'Expected test1, ISO catalog and new output directory');

const source=readSource(root),report={tree:buildId(),source:sha(source),cases:[]};
assert.equal(report.source,'a4bedf390d7d8d96b2ed07b3f135b74677868ea3631fd14c69a0b490265d3948');
mkdirSync(out);
function verifyAst(s,restart,bold){
  const {word}=s.ast();
  assert.deepEqual(word.sections.map(entry=>entry.pageLayout.footnoteColumns),[2,2]);
  assert.equal(word.settings.compatibilityMode,'15');
  assert.deepEqual(word.settings.compatibility.find(v=>v.name==='compatibilityMode'),
    {name:'compatibilityMode',uri:mode,value:'15'});
  assert.equal(word.numbering.abstracts[0].restartNumberingAfterBreak,restart);
  const paragraph=word.blocks[0];
  const runs=s.read({scope:'paragraph',id:paragraph.id,explainFormat:true}).word.runs;
  assert.equal(runs.length,1);
  assert.equal(runs[0].text,'Signal');
  assert.deepEqual(runs[0].glyphGlow,{color:'#2366AA',radius:5,alpha:1});
  assert.equal(!!runs[0].bold,bold);
  const labels=word.blocks.map(p=>p.listMarker.text);
  assert.deepEqual(labels,['1.','2.',restart?'1.':'3.']);
  for(const [index,p] of word.blocks.entries()){
    assert.equal(p.paraId,'2000000'+(index+1));
    assert.equal(p.textId,'3000000'+(index+1));
    assert.equal(p.id,'word:para:'+p.paraId);
  }
  assert.deepEqual(s.ast().container.missingTargets,[]);
  assert.equal(s.state().format,'docx');
  return {labels,glow:runs[0].glyphGlow,footnoteColumns:word.pageLayout.footnoteColumns,
    restart,compatibilityMode:word.settings.compatibilityMode,bold};
}
function documents(s,family,bytes,iso2026,missing){
  const entries=new Map(Object.entries(unzipSync(bytes)));
  const schema=[];
  for(const part of s.ast().container.parts.filter(p=>targets.includes(p.path))){
    const path=part.path;
    const wrong=missing==='number'?path===numbering:!!missing&&path===main;
    for(const [edition,archive] of [['E',undefined],['I',iso2026]]){
      const result=validateOoxmlSchema(entries,[part],family,undefined,{iso2026:archive});
      assert.equal(result.checkedParts,1);
      assert.equal(result.invalidParts,Number(wrong),path+' '+missing+' '+JSON.stringify(result.issues));
      if(wrong){
        const field={paragraph:'paraId',section:'footnoteColumns',number:'restartNumberingAfterBreak'}[missing];
        assert.ok(result.issues.some(i=>i.detail.includes(field)&&i.part===path));
      }
      schema.push({edition,path,issues:result.issues});
    }
  }
  assert.equal(schema.length,6);
  const info=Object.fromEntries(targets.map(p=>[p,inspectPart(entries.get(p),family)]));
  const {identity,uses}=info[main];
  assert.equal(identity.length,3);
  for(const [index,[,kind,attrs]] of identity.entries()){
    assert.equal(kind,'p');
    assert.deepEqual(attrs,[['paraId','2000000'+(index+1),missing!=='paragraph'],
      ['textId','3000000'+(index+1),missing!=='paragraph']]);
  }
  for(const [usesFor,target,count,invalid] of [[uses,'glow',1,'paragraph'],[uses,'footnoteColumns',2,'section'],
    [info[numbering].uses,'restartNumberingAfterBreak',1,'number']]){
    const use=usesFor.find(u=>u.name===target);
    assert.equal(use.count,count);
    assert.equal(use.ignorable,invalid===missing?0:count);
    assert.equal(use.known,true);
  }
  return {sha256:sha(bytes),info,schema};
}
for(const family of ['strict','transitional']){
  const label=family==='strict'?'Strict':'Transitional';
  const iso2026=readFileSync(join(iso,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
  for(const [restart,missing] of [[true],[false],[true,'paragraph'],[true,'section'],[true,'number']]){
    const key=family+'-'+(missing??(restart?'restart':'continue'));
    const file=(action,bytes)=>{
      const path=join(out,key+'-'+action+'.docx');
      writeFileSync(path,bytes,{flag:'wx'});
      const saved=readFileSync(path);
      assert.equal(sha(saved),sha(bytes));
      return saved;
    };
    const parts=unzipSync(source);
    extensionText(parts,family,restart,missing);
    const bytes=file('source',zipSync(parts,{mtime:new Date(2001,0,1)}));
    const doc=open(sourceName,bytes);
    try{
      const source=documents(doc,family,bytes,iso2026,missing);
      const row={key,source};
      report.cases.push(row);
      if(missing)continue;
      row.before=verifyAst(doc,restart,false);
      const before=doc.ast();
      assert.ok(doc.apply({kind:'word.setRunFormat',paragraphId:'word:para:20000001',startOffset:0,endOffset:6,
        format:{bold:true}}).changed);
      const edited=doc.ast();
      row.after=verifyAst(doc,restart,true);
      assert.ok(doc.undo());assert.equal(doc.ast(),before);verifyAst(doc,restart,false);
      assert.ok(doc.redo());assert.equal(doc.ast(),edited);verifyAst(doc,restart,true);
      const frozen=capture(doc),compiled=independent(frozen);
      assert.deepEqual([...frozen.xml.values()].filter(p=>p.modified).map(p=>p.path),[main]);
      for(const [writer,value] of Object.entries(compiled.bytes)){
        const saved=file(writer,value),cold=open(sourceName,saved);
        try{
          assert.deepEqual(verifyAst(cold,restart,true),row.after);
          const proof=documents(cold,family,saved,iso2026);
          const written=unzipSync(saved);
          for(const p of targets){
            assert.equal(xmlDigest(written[p]),astDigest(frozen.xml.get(p).tree));
            for(const field of ['payloads','identity','uses','hosts','positions'])
              assert.deepEqual(proof.info[p][field],source.info[p][field],p+' '+field);
          }
          row[writer]=proof;
        }finally{cold.close()}
      }
    }finally{doc.close()}
  }
}
assert.equal(sha(readSource(root)),report.source);
assert.equal(buildId(),report.tree);
writeFileSync(join(out,'text.json'),JSON.stringify(report,null,2)+'\n',{flag:'wx'});
console.log('Four section-numbering cases and six missing Ignorable controls under both editions.');
