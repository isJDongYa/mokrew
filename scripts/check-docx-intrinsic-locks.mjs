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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { evaluateWordFieldResults } = await installed('growth.document.docx/dist/engine/docxRuntime/wordFieldEvaluation.js');
import {fixture,groups,filename,values,verify} from './docx-intrinsic-fields.mjs';
const [root,out]=process.argv.slice(2);
const source=join(root,'__echoink_document_fixtures__','docx',filename);
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const sha=digest(readFileSync(source));
assert.ok(sha.startsWith('2eef563838e1'));
const refresh={kind:'word.refreshFields',report:true,locale:'en-US'};
for(const group of groups)for(const mode of ['simple','complex']){
  const label=group.id+'-'+mode;
  test(label+' protected, malformed, unlock and reattach twice',()=>{
    const input=fixture(readFileSync(source),[group],mode);
    let s=open(filename,input);
    const report={sha,input:digest(input),label,steps:[]};
    const record=(step,extra)=>report.steps.push({step,...extra,rows:values(s.ast().word)});
    const apply=command=>{
      const before=s.ast(),receipt=s.apply(command),after=s.ast();
      assert.equal(receipt.changed,true);assert.notEqual(before,after);
      assert.ok(s.undo()&&s.ast()===before);assert.ok(s.redo()&&s.ast()===after);
      return receipt;
    };
    const cold=step=>{
      const path=join(out,label+'-'+step+'.docx');
      writeFileSync(path,s.serialize());s.close();const bytes=readFileSync(path);s=open(filename,bytes);
      record(step,{hash:digest(bytes)});
    };
    try{
      const first=()=>s.ast().word.fields[0],id=first().id;
      const patch=changes=>({kind:'word.updateField',fieldId:id,...changes});
      const initial=evaluateWordFieldResults(s.ast(),refresh);
      assert.deepEqual(initial.writes.map(item=>item.result),group.expected);
      assert.equal(initial.unresolved.length,0);
      record('plan',{writes:initial.writes});
      const malformed=group.name==='SYMBOL'?'SYMBOL 0xdfff \\u':group.name+' \\s "invalid"';
      apply(patch({instruction:malformed}));
      const rejected=s.apply({...refresh,fieldIds:[id]});
      assert.equal(rejected.changed,false);assert.equal(rejected.diagnostics[0].reason,'field-unsupported-or-unresolved');
      assert.equal(first().result,'OLD');assert.equal(first().intrinsic,undefined);
      record('malformed',{diagnostics:rejected.diagnostics});
      assert.ok(s.undo());assert.equal(first().instruction,initial.writes[0].instruction);
      apply(patch({locked:true}));
      const receipt=apply(refresh);
      assert.equal(receipt.diagnostics[0].reason,'field-locked');assert.equal(first().result,'OLD');
      assert.throws(()=>s.apply(patch({result:'unsafe'})),/Unlock/u);
      cold('locked');assert.equal(first().locked,true);assert.equal(first().result,'OLD');
      apply(patch({locked:false}));apply({...refresh,fieldIds:[id]});
      verify(values(s.ast().word),group.expected,true);
      cold('unlocked');verify(values(s.ast().word),group.expected,true);
      const clean=evaluateWordFieldResults(s.ast(),refresh);
      assert.deepEqual(clean.writes,[]);assert.deepEqual(clean.unresolved,[]);
      assert.equal(s.apply(refresh).changed,false);
      cold('stable');verify(values(s.ast().word),group.expected,true);
      assert.equal(digest(readFileSync(source)),sha);
      writeFileSync(join(out,label+'.json'),JSON.stringify(report,null,2)+'\n');
    }finally{s.close()}
  });
}
