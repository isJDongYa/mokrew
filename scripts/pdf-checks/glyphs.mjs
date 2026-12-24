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
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fixtures, out, engine, setup, parse, sample, save, sha, read } from './support/runtime.mjs';

const ambiguous='pdf-core-mokrew-k082-conflict-20261214-6f4d.pdf';
const {readPdfAstOperation}=await engine('document/pdfDocumentAst');
const text=ast=>read(ast,{scope:'text',page:1,glyphDetails:true}).items;
const codes=item=>item.sourceCodes.map(s=>s.hex).join('');
function verifyRun(ast,item) {
  const {formText}=item.editTarget;
  if(formText) {
    // Form text has a page invocation and a separate text-showing operator.
    assert.equal(formText.calls[0].nodeId,item.editTarget.nodeId);
    for(const [i,call] of formText.calls.entries()){
      const invocation=readPdfAstOperation(ast,call.nodeId).operation;
      assert.equal(invocation.operator,'Do');
      assert.equal(invocation.operands.at(-1).value,call.formName);
      const next=formText.calls[i+1]??formText.leaf;
      assert.equal(next.streamObjectNumber,call.formObjectNumber);
      assert.equal(next.streamGenerationNumber,call.formGenerationNumber);
    }
  }
  const {nodeId,textOperandIndex}=formText?.leaf??item.editTarget;
  const {operation}=readPdfAstOperation(ast,nodeId);
  assert.ok(['Tj','TJ',"'",'"'].includes(operation.operator),nodeId);
  const data=operation.operands.at(-1);
  const operand=operation.operator==='TJ'?data.filter(v=>typeof v==='string')[textOperandIndex]:data;
  const raw=Buffer.from(operand,'latin1');
  assert.equal(raw.toString('hex').toUpperCase(),codes(item),nodeId);
  assert.equal(item.clusters.map(c=>c.text).join(''),item.text);
  assert.equal(item.sourceCodes.map(g=>g.unicode).join(''),item.text);
  assert.deepEqual(item.legalOffsets,[0,...item.clusters.map(c=>c.end)]);
  for (const [i,glyph] of item.glyphs.entries()){
    const source=item.sourceCodes[i];
    assert.ok(source.mapping && source.unicodeMapped && !source.conflict);
    assert.equal(raw.subarray(glyph.byteStart,glyph.byteEnd).toString('hex').toUpperCase(),source.hex);
    assert.equal(item.text.slice(glyph.start,glyph.end),source.unicode);
    assert.equal(glyph.byteStart,item.glyphs[i-1]?.byteEnd??0);
  }
  assert.equal(item.glyphs.at(-1).byteEnd,raw.length);
  return raw.length;
}

test('PDF-K-081 all editable text from the local numbered pages resolves to the unchanged AST operand',()=>{
  const entries=[];
  const failures=[];
  const totals={files:0,pages:0,runs:0,bytes:0,clusters:0};
  for(const file of readdirSync(fixtures).filter(f=>/^pdf-(?:\d{2}-|ui-|core-mokrew-).*\.pdf$/u.test(f)).sort()){
    const src=sample(file);
    let ast;
    try {ast=parse(src)}catch(error){failures.push({file,reason:error.message});continue}
    if(ast.model.security.encrypted) {failures.push({file,reason:'encrypted'});continue}
    const stats={file,sha256:sha(src),pages:ast.pages.length,runs:0,bytes:0,clusters:0};
    // The generated 1000-page stress test repeats the same font on each page.
    const pages=ast.pages.length>500?[1,731,ast.pages.length]:ast.pages.map((_,i)=>i+1);
    for(const page of pages){
      let offset=0;
      do {
        const result=read(ast,{scope:'text',page,glyphDetails:true,offset,limit:100});
        if(result.errors?.length) failures.push({file,page,reason:result.errors});
        for(const row of result.items){
          if(!row.editTarget)continue;
          try{
            stats.bytes+=verifyRun(ast,row);
            stats.runs++;
            stats.clusters+=row.clusters.length;
          }catch(error) {throw new Error([file,page,row.editTarget.nodeId,error.message.slice(0,200)].join(' '),{cause:error})}
        }
        offset=result.nextOffset;
      }while(offset!==undefined);
      totals.pages++;
    }
    stats.visited=pages.length;
    entries.push(stats);
    totals.files++;
    for (const field of ['runs','clusters','bytes']) totals[field]+=stats[field];
  }
  assert.ok(totals.files>70 && totals.runs>100 && totals.clusters>1000);
  console.log('Operand coverage',JSON.stringify(totals),'excluded',JSON.stringify(failures.map(f=>f.file)));
  save('operands',{entries,failures,totals});
});

test('PDF-K-081/082/085 CID, actual outline glyph, variable width bytes and missing Unicode are distinct',()=>{
  const name='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
  const row=text(parse(sample(name))).find(r=>r.reason==='unmapped');
  assert.deepEqual(row.sourceCodes.map(g=>[g.hex,g.cid,g.unicodeMapped]),[
    ['41',100,true],['8101',101,true],['8102',102,true],['8200',103,false]]);
  assert.deepEqual(row.sourceCodes.slice(0,3).map(g=>[g.unicode,g.mapping,g.gid]),[
    ['Ω','ToUnicode',3],['字','ToUnicode',2],['🚀','ToUnicode',3]]);
  assert.ok(row.sourceCodes[3].gid>0 && row.sourceCodes[3].mapping==='unmapped');
  assert.equal(row.editTarget,undefined);
  assert.deepEqual(row.clusters.map(g=>[g.start,g.end,g.byteStart,g.byteEnd]),[[0,1,0,1],[1,2,1,3],[2,4,3,5],[4,5,5,7]]);
  save('cid',{name,source:row.contentSource,glyphs:row.sourceCodes,clusters:row.clusters});
});

test('PDF-K-082/085 conflicting maps and split clusters cannot be forced by a forged text target or reverse encoding',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(ambiguous);
  const query=async doc=>(await ctx.query(doc,'text',{page:1,glyphDetails:true})).items;
  const initial=await query(id);
  const status=()=>ctx.send('document.status',{id});
  const first=await status();
  assert.deepEqual(initial.map(t=>t.reason),['conflicting-map','unmapped',undefined,undefined,'ligature','conflicting-map',undefined]);
  assert.ok(initial[0].sourceCodes[0].conflict && initial[5].sourceCodes[0].conflict);
  assert.deepEqual(initial[3].legalOffsets,[0,2,4,5]);
  assert.deepEqual(initial[3].clusters.map(c=>[c.start,c.end,c.glyphStart,c.glyphEnd]),[[0,2,0,1],[2,4,1,3],[4,5,3,4]]);
  const command=(row,fields)=>({operation:'replaceText',pageNumber:1,...fields,target:row.editTarget??{
    ...initial[2].editTarget,nodeId:row.astSelection.nodeId,operatorIndex:row.contentSource.operatorIndex}});
  const submit=async edit=>ctx.tool('document_edit',{id,revision:(await status()).revision,edit});
  for(const index of [0,1,4,5]) {
    const blocked=initial[index];
    assert.equal(blocked.editTarget,undefined);
    await assert.rejects(submit(command(blocked,{text:'J'})),/冲突|支持|限制|只读|unmapped|ligature|conflicting|编辑/);
  }
  for(const start of [1,3]){
    await assert.rejects(submit(command(initial[3],{replacements:[{start,end:start+1,text:'K'}]})),/whole glyphs/);
  }
  for(const text of ['B','I','�','D']){
    await assert.rejects(submit(command(initial[6],{text})),/encode|映射/);
  }
  assert.deepEqual(await status(),first);
  assert.deepEqual(readFileSync(path),sample(ambiguous));
  const change=(row,start,end,text)=>command(row,{replacements:[{start,end,text}]});
  await submit({operation:'batch',edits:[change(initial[2],2,3,'K'),change(initial[3],2,4,'K')]});
  const before=initial.map(codes),expected=before.slice();
  expected[2]='44434B';
  expected[3]='454B4A';
  assert.deepEqual((await query(id)).map(codes),expected);
  for(const [direction,values] of [['undo',before],['redo',expected]]){
    await ctx.send('document.command',{id,direction});
    assert.deepEqual((await query(id)).map(codes),values);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const reopened=await ctx.send('document.open',{path,editor:true});
  const final=await query(reopened.id);
  assert.deepEqual(final.map(codes),expected);
  assert.equal(final[3].text,'😀KJ');
  const result=readFileSync(path);
  writeFileSync(join(out,'glyphs.pdf'),result);
  save('clusters',{source:sha(sample(ambiguous)),output:sha(result),before,expected,actual:final.map(codes),
    initial:initial.map(i=>({text:i.text,clusters:i.clusters,reason:i.reason}))});
}));
