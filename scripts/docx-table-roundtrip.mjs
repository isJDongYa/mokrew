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
import { buildId, documentCheck, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const main='word/document.xml';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const word=s=>s.ast().word;
const table=s=>word(s).blocks.find(b=>b.type==='table');
const cell=(t,r,c)=>t.rows[r].cells[c];
const apply=(s,cmd)=>{
  const result=s.apply(cmd);
  assert.equal(result.changed,true,cmd.kind);
  return result;
};
function structure(s) {
  const summary=[];
  const visit=blocks=>{
    for (const t of blocks.filter(b=>b.type==='table')) {
      const rows=[];
      let page;
      do {
        page=readDocxAgentView(s.ast(),{scope:'table',id:t.id,offset:rows.length,limit:100}).word;
        assert.equal(page.gridIssues,undefined);
        assert.equal(page.offset,rows.length);
        rows.push(...page.items);
        if(page.nextOffset!==undefined) assert.ok(page.items.length && page.nextOffset===rows.length);
      } while(page.nextOffset!==undefined);
      assert.equal(rows.length,t.rows.length);
      const width=t.columnWidths.reduce((total,w)=>total+Math.round(w*20),0)/20;
      if(t.width?.type==='points') assert.equal(t.width.value,width,t.id);
      const spans=[];
      let previous=new Map();
      for(const [y,r] of t.rows.entries()) {
        let x=r.gridBefore??0;
        const active=new Map();
        for(const [j,c] of r.cells.entries()) {
          const span=c.colSpan??1;
          assert.equal(c.gridColumnIndex,x);
          assert.equal(c.blocks.filter(b=>!(b.type==='image'&&b.inParagraph)).at(-1)?.type,'paragraph','cell terminator '+c.id);
          const projection=rows[y].cells[j];
          assert.equal(projection.id,c.id);
          let master=c.id;
          if(c.verticalMerge==='continue'){
            const prior=previous.get(x);
            assert.equal(prior?.span,span);
            master=prior.id;
          }
          if(c.verticalMerge) active.set(x,{id:master,span});
          if(c.verticalMerge==='restart'){
            const next=t.rows[y+1]?.cells.find(q=>q.gridColumnIndex===x);
            assert.equal(next?.verticalMerge,'continue','dangling restart in '+t.id);
            assert.equal(next.colSpan??1,span);
          }
          assert.equal(projection.masterCellId,master);
          if(span!==1||c.verticalMerge) spans.push([y,x,span,c.verticalMerge??'horizontal']);
          x+=span;
          visit(c.blocks);
        }
        assert.equal(x+(r.gridAfter??0),t.columnWidths.length,'logical column coverage');
        previous=active;
      }
      summary.push({rows:t.rows.length,columns:t.columnWidths,width,spans,omissions:t.rows.map(r=>[r.gridBefore??0,r.gridAfter??0])});
    }
  };
  visit(word(s).blocks);
  return summary;
}

// Verify each accepted edit from AST through history and OPC, then reopen
// only after every original session has been closed by its caller.
export async function tableRoundTrip(suite, defaultId, samples) {
  const {fixtures:root,output}=documentCheck('docx',suite);
  const report={build:buildId(),samples:{},edits:[],refused:[]};
  const source={};
  for(const [id,name,shaPrefix] of samples){
    const bytes=source[id]=readFileSync(join(root,name));
    assert.ok(hash(bytes).startsWith(shaPrefix));
    const s=open(name,bytes);
    const validation=await s.validateSchema(undefined,main);
    report.samples[id]={name,sha256:hash(bytes),issues:validation.issues.map(i=>i.xpath),tables:structure(s)};
    s.close();
  }
  const coldChecks=[];
  function next(id,bytes=source[id]){
    const session=open(report.samples[id].name,Buffer.from(bytes));
    return session;
  }
  async function trial(s,id,label,command,verify,ids=[defaultId]) {
    const before=s.ast(), beforeBytes=s.save(), revisions=[s.state().revision];
    const result=apply(s,command);
    revisions.push(s.state().revision);
    const after=s.ast();
    const evidence=verify(s);
    const tables=structure(s);
    assert.ok(s.undo());
    revisions.push(s.state().revision);
    assert.strictEqual(s.ast(),before);
    assert.deepEqual(s.save(),beforeBytes);
    assert.ok(s.redo());
    revisions.push(s.state().revision);
    assert.strictEqual(s.ast(),after);
    const bytes=s.save(), name=label+'.docx';
    writeFileSync(join(output,name),bytes);
    const packed=unzipSync(bytes), prior=unzipSync(beforeBytes);
    const compiled=unzipSync(compileDocxArchive(after,readOoxmlArchive(beforeBytes)));
    assert.deepEqual(packed,compiled,label+' native AST compilation');
    const keys=new Set([...Object.keys(packed),...Object.keys(prior)]);
    const changed=[...keys].filter(k=>!prior[k]||!packed[k]||hash(prior[k])!==hash(packed[k])).sort();
    assert.deepEqual(changed,[...result.changedParts].sort(),label+' changed parts');
    // Every editing session closes before the first cold check.
    coldChecks.push(async()=>{
      const reopened=next(id,readFileSync(join(output,name)));
      assert.deepEqual(verify(reopened),evidence,label+' reopens');
      assert.deepEqual(structure(reopened),tables,label+' structure');
      const validated=await reopened.validateSchema(undefined,main);
      assert.equal(validated.checkedParts,1);
      const issues=validated.issues.map(i=>i.xpath);
      // The validator omits [1] when an element had no sibling of its name.
      const normalized=paths=>paths.map(path=>path.replace('/w:body/w:tbl[1]/','/w:body/w:tbl/'));
      assert.deepEqual(normalized(issues),normalized(report.samples[id].issues),label+' schema');
      report.edits.push({ids,id,label,command:command.kind,revisions,undo:true,redo:true,compiledFromAst:true,reopened:true,source:hash(beforeBytes),
        output:name,hash:hash(bytes),changed,issues,tables,evidence});
      console.log(label,'✓');
      reopened.close();
    });
  }
  function denied(s,id,label,command,match,ids=[defaultId]){
    const before=s.ast(),bytes=s.save(),state=s.state();
    let message;
    assert.throws(()=>s.apply(command),e=>{message=e.message;return match.test(message)},label);
    assert.strictEqual(s.ast(),before);
    assert.deepEqual(s.state(),state);
    assert.deepEqual(s.save(),bytes);
    report.refused.push({ids,id,label,command:command.kind,message,unchanged:true});
    console.log(label,'refused');
  }
  async function finish(){
    for(const check of coldChecks) await check();
    for(const [id,{name,sha256}] of Object.entries(report.samples)){
      assert.equal(hash(readFileSync(join(root,name))),sha256,id+' source untouched');
    }
    assert.equal(report.build,buildId());
    writeFileSync(join(output,suite+'.json'),JSON.stringify(report,null,2)+'\n');
    console.log(report.build,report.edits.length+' edits',report.refused.length+' refusals');
  }
  return {next,trial,denied,finish,apply,table,word,cell,root,main,hash,report};
}
