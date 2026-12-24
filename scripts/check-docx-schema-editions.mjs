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
import { buildId, installed } from './document-check.mjs';
// Exercise the native AST and compiler with both OOXML families in memory.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {editionInputs,readSource,main,settings,sha} from './docx-edition-inputs.mjs';

const samples = process.argv[2] ?? process.env.MOKREW_TEST1_DIR;
assert.ok(samples, 'Set MOKREW_TEST1_DIR or pass a sample directory');
const root = resolve(samples), out = process.argv[3];
const source=readSource(root);
const report={tree:buildId(),source:sha(source),rows:[]};
const rules={'hint-cs':'hint-cs','fmt-decimalFullWidth2':'strict-number-format','math-empty':'math-empty-delete','pict-office':'picture-office-lock'};
const byType=new Set(['lexical','structure','xml']);
if(out)mkdirSync(out,{recursive:true});
after(()=>{
  assert.equal(sha(readSource(root)),report.source);
  if(out)writeFileSync(join(out,'ecma.json'),JSON.stringify(report,null,2)+'\n');
});
function authored(bytes,path,edited=false){
  const text=strFromU8(unzipSync(bytes)[path]);
  const tree=parseOoxmlXml(text,path);
  const element=node=>node.kind==='element';
  const root=tree.children.find(element);
  const owner=path===settings?root:root.children.find(node=>node.name?.localName==='body');
  const generated=new Set(['http://schemas.microsoft.com/office/word/2010/wordml',
    'http://www.w3.org/2000/xmlns/','urn:mokrew:word-identifiers:2026']);
  const walk=node=>[node.name.namespaceUri,node.name.localName,
    node.attributes.filter(a=>!generated.has(a.name.namespaceUri)).map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
    node.children.filter(n=>element(n)||n.kind==='text'&&n.value.trim()).map(n=>element(n)?walk(n):n.value)];
  const nodes=owner.children.filter(element);
  if(edited&&path===main){
    const added=nodes.findIndex(node=>JSON.stringify(walk(node)).includes('Edition control'));
    assert.notEqual(added,-1);
    nodes.splice(added,1);
  }
  return sha(JSON.stringify(nodes.map(walk)));
}
async function validate(s,row){
  const {ecma,iso,target,family,name,label}=row;
  const before=s.state(),ast=s.ast();
  const v=await s.validateSchema(undefined,target);
  assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),before);
  assert.equal(v.family,family,name);
  assert.equal(v.edition,'ECMA-376:2016');
  assert.equal(v.strictDefaultsAdjusted,family==='strict');
  assert.equal(v.comparisonScope,'known-rules');
  assert.equal(v.checkedParts,1);assert.equal(v.skippedParts,0);
  assert.equal(v.invalidParts,Number(ecma==='invalid'),name+' '+JSON.stringify(v.issues));
  assert.equal(v.issueCount,v.issues.length);
  for(const issue of v.issues){
    assert.equal(issue.part,target);assert.ok(byType.has(issue.category));
    assert.ok(issue.xpath,name);
  }
  const expected=ecma===iso?[]:[{part:target,rule:rules[label],ecma2016:ecma==='valid'?'accepted':'rejected',iso2026:iso==='valid'?'accepted':'rejected'}];
  assert.deepEqual(v.versionDifferences,expected,name);
  if(label==='hint-cs')assert.equal(v.issues[0].category,'lexical');
  if(label==='math-empty'||label.startsWith('miss-'))assert.equal(v.issues[0].category,'structure');
  return {invalid:v.invalidParts,issues:v.issues.map(i=>[i.category,i.xpath,sha(i.detail)]),versionDifferences:v.versionDifferences};
}
for(const family of ['strict','transitional'])test('IS-01 '+family+' 54 ECMA cases and two save/reopen modes',async()=>{
  for(const row of editionInputs(source)){
    if(row.family!==family)continue;
    const {name,bytes,target,ecma,iso,sourceHash,partHash}=row;
    const record={name,family,sourceHash,partHash,target,ecma,iso};
    if(ecma==='reject'){
      assert.throws(()=>open(name,bytes),error=>{
        record.refused=error.message;
        return /MustUnderstand/u.test(error.message);
      });
      report.rows.push(record);
      continue;
    }
    const s=open(name,bytes),ast=s.ast();
    try{
      record.original=await validate(s,row);
      record.authored=authored(bytes,target);
      const fullReport=await s.validateSchema();
      assert.deepEqual(fullReport.versionDifferences,record.original.versionDifferences);
      const command={kind:'word.insertParagraph',text:'Edition control'};
      const before=s.state().revision;
      const receipt=s.apply(command);
      assert.equal(receipt.changed,true,name);
      const changed=s.ast();
      assert.ok(s.undo());assert.strictEqual(s.ast(),ast);
      assert.ok(s.redo());assert.strictEqual(s.ast(),changed);
      record.command={kind:command.kind,before,after:s.state().revision,parts:receipt.changedParts};
      record.outputs=[];
      for(const mode of ['incremental','full']){
        const data=compileDocxArchive(changed,readOoxmlArchive(bytes),mode);
        const label=mode+'-'+name;
        if(out)writeFileSync(join(out,label),data);
        const saved=out?readFileSync(join(out,label)):data;
        const same=authored(saved,target,true);
        assert.equal(same,record.authored,name+' source node changed');
        const cold=open(label,saved);
        try{
          const verify=await validate(cold,row);
          assert.equal(verify.invalid,record.original.invalid);
          assert.deepEqual(verify.issues.map(i=>[i[0],i[2]]),record.original.issues.map(i=>[i[0],i[2]]));
          assert.ok(cold.ast().word.blocks.some(b=>b.text===command.text));
          record.outputs.push({mode,sha:sha(saved),authored:same,issues:verify.issues.length});
        }finally{cold.close()}
      }
      report.rows.push(record);
    }finally{s.close()}
  }
  const group=report.rows.filter(r=>r.family===family);
  assert.equal(group.length,54);
  assert.equal(group.filter(r=>r.refused).length,1);
  assert.equal(group.filter(r=>r.ecma!==r.iso).length,3);
});
