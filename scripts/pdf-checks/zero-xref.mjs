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
import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setup, save, sha, out, sample, parse, read } from './support/runtime.mjs';

const inputs=['pdf-returned-origin-zero-1f803a2b8d9ada.pdf','pdf-returned-popup-zero-f9bbe388396cdc.pdf'];
const missing=['19 0','20 0','26 0'];
function swap(src,old,next) {
  const position=src.indexOf(old);
  assert.ok(position>=0);assert.equal(old.length,next.length);
  const bytes=Buffer.from(src);
  bytes.write(next,position,'latin1');
  return bytes;
}
function issue(bytes,reason) {
  let observed;
  assert.throws(()=>parse(bytes,{repairPageTree:false}),error=>{
    observed={message:error.message,...error};
    return error.code==='pdf-xref-object' && error.failure===reason;
  });
  return observed;
}

test('PDF-K00-008 / PDF-S02-009 zero offsets never alias the first live object',()=>{
  const reports=[];
  for(const id of inputs) {
    const bytes=sample(id);
    const original=issue(bytes,'zero-offset');
    assert.deepEqual(original.actual,{objectNumber:1,generationNumber:0});
    assert.deepEqual([original.objectNumber,original.generationNumber,original.offset,original.revision,original.section],[19,0,0,0,0]);
    assert.match(original.message,/19 0.+declared offset 0.+zero-offset/u);
    const entry='0000000000 00000 n';
    const mismatch=issue(swap(bytes,entry,'0000000015 00000 n'),'identity-mismatch');
    assert.equal(mismatch.offset,15);
    const wrongFirst=issue(swap(bytes,'0000000015 00000 n',entry),'zero-offset');
    assert.equal(wrongFirst.objectNumber,1);
    assert.equal(wrongFirst.actual.objectNumber,1);
    assert.equal(sha(bytes),sha(sample(id)));
    reports.push({id,sourceDigest:sha(bytes),original,mismatch,wrongFirst});
  }
  save('strict-zero',reports);
});

test('PDF-K00-009/010 a quarantined AST can only be published to a separate, strictly reopened file',()=>setup(async({send,project,tool})=>{
  const results=[];
  for(const id of inputs) {
    const src=sample(id),templatePath=join(project,id),path=join(project,'recovered-'+id);
    writeFileSync(templatePath,src);
    const params={templatePath,path,pdfRecovery:'zero-offset'};
    const request=async input=>{
      let result=await send('tool.invoke',{name:'document_create',input});
      if(!result.ok) throw new Error(result.text);
      return result;
    };
    await assert.rejects(tool('document_read',{path:templatePath,pdf:{scope:'overview'}}),/zero-offset/);
    await assert.rejects(request({path,templatePath,previewOnly:true}),/zero-offset/);
    await assert.rejects(request(params),/预演/);
    const plan=JSON.parse((await request({...params,previewOnly:true})).text);
    const {recovery,templateVersion}=plan;
    assert.equal(recovery.sourceDigest,sha(src));
    assert.equal(recovery.copyOnly,true);
    assert.deepEqual(recovery.uncertain.map(entry=>entry.object),missing);
    assert.ok(recovery.uncertain.every(entry=>entry.offset===0&&entry.reason==='missing-object'));
    assert.ok(recovery.reachable.includes('1 0') && missing.every(key=>!recovery.reachable.includes(key)));
    assert.ok(recovery.unreachable.length && recovery.reachable.every(key=>!recovery.unreachable.includes(key)));
    assert.deepEqual(recovery.detached,[{object:'22 0',field:'Parent',target:'19 0'}]);
    assert.equal(recovery.risk.length,3);
    assert.equal(plan.structure.pages.length,2);
    assert.equal(existsSync(path),false);
    const blocked=[];
    const refuse=(input,reason)=>assert.rejects(request(input),error=>{
      blocked.push(error.message);
      return reason.test(error.message);
    });
    await refuse({...params,path:templatePath,templateVersion},/不能覆盖/);
    assert.deepEqual(readFileSync(templatePath),src);
    writeFileSync(templatePath,swap(src,'/Subtype/Popup/P 3 0 R','/Subtype/Stamp/P 3 0 R'));
    await refuse({...params,templateVersion},/版本/);
    await refuse({...params,previewOnly:true},/不能安全移除/);
    writeFileSync(templatePath,swap(src,'0000000015 00000 n','0000000000 00000 n'));
    await refuse({...params,previewOnly:true},/目录|catalog/);
    const filler=src.toString('latin1').match(/(\d{10}) 00000 n\r\n/g).at(-1).slice(0,10);
    writeFileSync(templatePath,swap(src,filler+' 00000 n','0000000000 00000 n'));
    await refuse({...params,previewOnly:true},/交叉引用表前|登记|重叠/);
    assert.equal(existsSync(path),false);
    writeFileSync(templatePath,src);
    await request({...params,templateVersion});
    const bytes=readFileSync(path);
    const ast=parse(bytes,{repairPageTree:false});
    assert.equal(ast.pages.length,2);assert.equal(ast.pageTreeRepairs.length,0);
    assert.equal(ast.model.xref.revisions.length,1);
    assert.deepEqual(ast.model.xref.repairs,[]);
    assert.deepEqual(ast.model.objectReferences.unresolved,[]);
    assert.equal(ast.model.objects.size,recovery.reachable.length);
    const page=ast.model.getPages()[0];
    assert.deepEqual(ast.model.getPages()[1].dict.entries.Annots.map(ref=>ast.model.resolve(ref).entries.Subtype.value),['Text','Square']);
    const notes=page.dict.entries.Annots.map(ref=>ast.model.resolve(ref).entries);
    assert.equal(notes.length,id===inputs[0]?7:8);
    assert.equal(notes.filter(n=>n.Subtype.value==='Popup'&&!n.Parent).length,1);
    assert.equal(notes.filter(n=>n.Subtype.value==='Caret'&&n.Contents==='dock').length,1);
    assert.equal(notes.filter(n=>n.Subtype.value==='StrikeOut'&&ast.model.resolve(n.IRT)?.entries.Contents==='dock').length,1);
    const text=read(ast,{scope:'text',page:1}).items.map(item=>item.text);
    assert.ok(text.includes('Record the gate identifier'));
    const cold=await tool('document_read',{path,pdf:{scope:'text',page:1}});
    assert.equal(cold.content.origin.kind,'saved');
    assert.deepEqual(cold.content.items.map(item=>item.text),text);
    await assert.rejects(request({...params,templateVersion}));
    assert.deepEqual(readFileSync(path),bytes);
    assert.deepEqual(readFileSync(templatePath),src);
    assert.deepEqual(sample(id),src);
    writeFileSync(join(out,'recovered-'+id),bytes);
    results.push({id,source:sha(src),templateVersion,recovery,blocked,objects:ast.model.objects.size,strict:true,
      unknownReferences:0,annotations:notes.map(n=>n.Subtype.value),text,digest:sha(bytes),reopened:cold.content.origin.kind});
  }
  save('recovery',results);
}));
