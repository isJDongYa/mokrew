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
import { treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { parse, read, engine, sha, sample, save, compile, out } from './support/runtime.mjs';
import { environmentBonds } from './support/raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {readPdfAstOperation:op}=await engine('document/pdfDocumentAst');
const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
const name='arch07-R417-6664a25f.pdf';
const input=sample(name),build=sha(readFileSync(treeLock));
const query=ast=>read(ast,{scope:'text',page:1,glyphDetails:true},{environmentBonds}).items;
const capture=ast=>{
  const texts=query(ast);
  const first=texts[0].editTarget.nodeId;
  const selected=texts.filter(r=>r.editTarget.nodeId===first);
  const {operation}=op(ast,first);
  const args=operation.operator==='Tj' ? operation.operands : operation.operands[0];
  assert.ok(['TJ','Tj'].includes(operation.operator));
  const strings=args.map((v,i)=>({v,i})).filter(v=>typeof v.v==='string');
  assert.equal(strings.length,selected.length);
  const runs=selected.map((t,i)=>{
    const {v,i:position}=strings[i];
    const raw=Buffer.from(v,'latin1');
    assert.equal(t.editTarget.textOperandIndex,i);
    assert.equal(t.sourceCodes.map(g=>g.hex).join(''),raw.toString('hex').toUpperCase());
    assert.deepEqual(t.legalOffsets,[0,...t.clusters.map(c=>c.end)]);
    assert.equal(t.glyphs.length,t.sourceCodes.length);
    const codes=t.glyphs.map((g,j)=>{
      const c=t.sourceCodes[j];
      assert.ok((Number.isInteger(c.gid)||c.glyphName==='space'&&c.unicode===' ')&&c.unicodeMapped,JSON.stringify(c));
      assert.equal(raw.subarray(g.byteStart,g.byteEnd).toString('hex').toUpperCase(),c.hex);
      assert.equal(t.text.slice(g.start,g.end),c.unicode);
      assert.equal(g.byteStart,j?t.glyphs[j-1].byteEnd:0);
      return {gid:c.gid,name:c.glyphName,code:c.hex,text:c.unicode,span:[g.start,g.end],bytes:[g.byteStart,g.byteEnd],baseline:g.baseline};
    });
    assert.equal(t.glyphs.at(-1).byteEnd,raw.length);
    return {text:t.text,codes,index:i,position};
  });
  return {operator:operation.operator,args,runs,neighbor:texts.at(-1).text};
};
const doc=open(name,input,{environmentBonds});
const initial=doc.ast(),before=capture(initial);
assert.deepEqual(before.args,['ALPHA 417']);
const old=query(initial)[0].editTarget;
doc.apply({operation:'replaceText',pageNumber:1,target:old,flow:'preserve-position',replacements:[{start:2,end:4,text:'I'}]});
const edit=capture(doc.ast());
assert.equal(edit.operator,'TJ');assert.deepEqual(edit.args,['ALI',-1111,'A 417']);
assert.equal(edit.neighbor,before.neighbor);
const prior=before.runs[0].codes.slice(4);
assert.equal(edit.runs[1].codes.length,prior.length);
for(const [i,c]of edit.runs[1].codes.entries()){
  assert.equal(c.code,prior[i].code);
  assert.equal(c.gid,prior[i].gid);
  assert.ok(c.baseline.every((x,a)=>Math.abs(x-prior[i].baseline[a])<1e-10));
}
assert.ok(doc.undo());assert.deepEqual(capture(doc.ast()),before);
assert.ok(doc.redo());assert.deepEqual(capture(doc.ast()),edit);
const file=join(out,'segmented.pdf');
writeFileSync(file,doc.save());doc.close();
const raw=readFileSync(file);
const cold=open(name,raw,{environmentBonds});
const reopened=capture(cold.ast());
assert.deepEqual(reopened,edit);
const target=query(cold.ast())[1].editTarget;
cold.apply({operation:'replaceText',pageNumber:1,target,text:'A 418'});
const second=capture(cold.ast());
assert.deepEqual(second.args,['ALI',-1111,'A 418']);
assert.ok(cold.undo());assert.deepEqual(capture(cold.ast()),reopened);
assert.ok(cold.redo());assert.deepEqual(capture(cold.ast()),second);
const updated=join(out,'updated.pdf');
writeFileSync(updated,cold.save());cold.close();
assert.deepEqual(capture(parse(readFileSync(updated))),second);
assert.equal(sha(sample(name)),sha(input));
save('source-range',{name,build,source:sha(input),output:sha(raw),updated:sha(readFileSync(updated)),before,edit,reopened,second});

// Drop the final cross-reference and trailer of a genuine second update.
const bytes=readFileSync(updated),last=bytes.lastIndexOf(Buffer.from('\nxref\n'));
assert.ok(last>raw.length && bytes.subarray(0,raw.length).equals(raw));
const incomplete=bytes.subarray(0,last);
const path=join(out,'incomplete.pdf');
writeFileSync(path,incomplete);
const damaged=parse(readFileSync(path));
const info=read(damaged,{scope:'overview'});
const diagnosis=read(damaged,{scope:'diagnostics'});
const recovered=read(damaged,{scope:'text',page:1,glyphDetails:true});
const policy=plan(damaged,'full');
assert.equal(info.capabilities.edit,false);
assert.equal(diagnosis.items[0].code,'pdf-xref.incomplete-revision');
assert.equal(diagnosis.items[0].offset,raw.length);
assert.equal(policy.canCompile,false);
assert.ok(policy.blockers.some(b=>b.code==='incomplete-revision'));
assert.deepEqual(recovered.items.map(r=>r.text),['ALI','A 417',before.neighbor]);
assert.ok(recovered.items.every(r=>!r.editTarget));
assert.throws(()=>open(name,incomplete),/未完成修订/u);
assert.throws(()=>writeFileSync(path,compile(damaged,{mode:'full'})),{code:'incomplete-revision'});
assert.deepEqual(readFileSync(path),incomplete);
assert.deepEqual(compile(damaged),incomplete);
save('truncation',{name,build,input:sha(bytes),truncated:sha(incomplete),after:sha(readFileSync(path)),boundary:raw.length,
  error:diagnosis.items[0],visible:recovered.items.map(r=>r.text),syntax:info.syntax,canEdit:info.capabilities.edit,policy});
console.log('Verified glyph identity, operand positions, second operand edit and last complete revision');
