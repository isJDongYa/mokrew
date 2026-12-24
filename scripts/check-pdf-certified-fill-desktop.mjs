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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {basename,join} from 'node:path';
import {owner,tool,page,action,stage} from './check-pdf-core-metrics-desktop.mjs';

const name=process.env.MOKREW_TEST_FILL_FILE;
assert.ok(name && name===basename(name) && name.endsWith('.pdf'));
export const certifiedFillFiles=[name];
const sha=data=>createHash('sha256').update(data).digest('hex');
export async function checkCertifiedFill(ctx){
  const {tree,project,resize,openOffice,activeDocument,host,evaluate,ui,hit,mouseClick,shot,until,
    saveDocument,reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const source=join(project,name),original=readFileSync(source);
  const evidence={build:sha(readFileSync(join(tree,'tree-lock.json'))),name,source:sha(original),rounds:[]};
  const record=()=>writeFileSync(join(out,'certification.json'),JSON.stringify(evidence,null,2));
  const state=async()=>{
    const id=await activeDocument();
    const {cursor,revision,historyNode,dirty,mode}=await host.runtime.dispatch('document.status',{id});
    return {id,cursor,revision,historyNode,dirty,mode};
  };
  const read=async scope=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope}})).content;
  const check=stage(1)+' .pdf-page-widget input[aria-label="Approved"]';
  const wait=value=>until(async()=>(await read('fields')).items.find(f=>f.name==='Approved')?.value===value &&
    await evaluate('!!'+ui(check)+'?.offsetWidth && '+ui(check)+'.checked==='+String(value==='Yes')),
    'AST and mounted checkbox '+value);
  const start=async()=>{
    if((await state()).mode!=='edit')await hit('edit certified document','button.document-mode[aria-label="编辑"]:enabled');
    await hit('fill only','.document-ribbon '+action('填写字段')+':enabled');
    assert.equal(await evaluate('!!'+ui('.document-ribbon [role=tab][aria-label="编辑"]')),false);
  };
  await owner(ctx);
  await resize(1520,960);
  await openOffice(name,page(1));
  let prior=original;
  for(const [n,from,to] of [[0,'Off','Yes'],[1,'Yes','Off']]){
    const pre=(await read('signatures')).items[0];
    assert.deepEqual([pre.trust,pre.integrity,pre.permission,pre.revision,pre.laterRevisions],['trusted','valid',2,1,n]);
    await start();
    await wait(from);
    const before=await state(),{id,revision}=before;
    const fill={operation:'setFormFieldValue',fieldName:'Approved',value:to};
    const body={operation:'appendText',pageNumber:1,text:'BODY BLOCKED',x:80,y:77,fontSize:15};
    const row={from,to,before,pre,blocked:[]};
    evidence.rounds.push(row);
    const preview=async edit=>(await tool(ctx,'document_edit',{id,revision,edit,previewOnly:true})).content;
    row.plan=await preview(fill);
    const {certification,actions,canCompile,output}=row.plan;
    assert.deepEqual([actions.fill,actions.editContent,actions.annotate,actions.sign,actions.assemble],[true,false,false,'denied',false]);
    assert.deepEqual([certification.signedRevision,certification.laterRevisions,certification.permission,
      certification.strategy,certification.fields,certification.byteRange],[1,n,2,'incremental',['Approved'],pre.byteRange]);
    assert.deepEqual([canCompile,output.strategy,output.preservePrefix,output.objects],[true,'incremental',true,['10 0']]);
    for(const edit of [body,{operation:'batch',edits:[fill,body]},{operation:'resetForm'}]){
      const plan=await preview(edit);
      assert.deepEqual(plan.certification,certification);
      assert.deepEqual([plan.changed,plan.canCompile,plan.blockers[0].code,plan.output.strategy],[false,false,'PDF_CERTIFICATION_DENIED','blocked']);
      await assert.rejects(tool(ctx,'document_edit',{id,revision,edit}),/认证签名/u);
      row.blocked.push({operation:edit.operation,plan});
      assert.deepEqual(await state(),before);
      assert.deepEqual(readFileSync(source),prior);
      await wait(from);
    }
    record();
    await shot('certified-plan-'+n);
    if(n===0) await mouseClick(check);
    else await tool(ctx,'document_edit',{id,revision,edit:fill});
    await wait(to);
    row.edited=await state();
    assert.equal(row.edited.cursor,before.cursor+1);
    for(const [label,value] of [['撤销',from],['重做',to]]){
      await hit(label,'.office-quick-actions '+action(label)+':enabled');
      await wait(value);
      row[label]=await state();
    }
    assert.equal(row['重做'].historyNode,row.edited.historyNode);
    await shot('certified-fill-'+n);
    await saveDocument();
    const bytes=readFileSync(source);
    assert.ok(bytes.length>prior.length);
    assert.deepEqual(bytes.subarray(0,prior.length),prior);
    writeFileSync(join(out,'filled-'+n+'.pdf'),bytes);
    row.output=sha(bytes);
    prior=bytes;
    await reopenSavedOffice(name,page(1));
    row.reopened=(await read('signatures')).items[0];
    assert.deepEqual([row.reopened.trust,row.reopened.integrity,row.reopened.revision,
      row.reopened.laterRevisions,row.reopened.changeScope.status],['trusted','valid',1,n+1,'permitted-form-fill']);
    assert.deepEqual(row.reopened.byteRange,pre.byteRange);
    assert.equal((await read('fields')).items.find(f=>f.name==='Approved').value,to);
    record();
  }
  await start();
  await wait('Off');
  await hit('inspect signature','.document-ribbon '+action('数字签名')+':enabled');
  await until(()=>evaluate('document.body.innerText.includes("签名后仅填写了允许的表单字段")'),'verified form changes');
  await shot('certified-signature-status');
  console.log('Verified two incremental fills with unchanged certified prefix',evidence.rounds.map(r=>r.output));
}
