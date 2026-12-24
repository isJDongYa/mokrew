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
import { engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync, copyFileSync } from 'node:fs';
import { join } from 'node:path';
const file='pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf';
const bytes=sample('font-87/MokrewLocalCjkTest-ee38813e.ttf');
assert.equal(sha(bytes),'ee38813ea00c3e32add4268fff7fff9e39417b4913cb13be2415164a47807cc2');
const fontBase64=bytes.toString('base64');
const selector={page:2,order:'drawing',fontDiagnostics:true,glyphDetails:true};
const {previewPdfDocumentAstCommand:preview,createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const ask=ast=>read(ast,{scope:'text',...selector}).items;
const command=(target,text='王明龘',overrides={})=>({operation:'replaceTextWithFont',pageNumber:2,start:0,end:2,target,
  replacement:{fontBase64,text,missingOnly:true,extendLine:true,...overrides}});
const original=sample(file),base=parse(original);
function recorded(rows) {
  return rows.flatMap(r=>r.glyphs.map((g,i)=>[r.text.slice(g.start,g.end),g.origin,g.nativeAdvance,
    r.sourceCodes[i].hex,r.sourceCodes[i].gid,r.fontDiagnostics.sha256,r.fontDiagnostics.fontResource]));
}
const old=recorded(ask(base));
function check(rows) {
  const actual=recorded(rows);
  assert.deepEqual(actual.slice(0,2),old);
  assert.deepEqual(actual.at(2).slice(0,6),['龘',[79,364],22,'0001',22550,sha(bytes)]);
  assert.equal(actual.length,3);
  return actual;
}
test('PDF-K-087 subset retains glyph codes through substitution, rejects unauthorized expansion and mismatched faces',()=>{
  const s=open(file,original),ast=s.ast(),target=ask(ast)[0].editTarget;
  const weight=Buffer.from(bytes);
  const record=weight.indexOf('OS/2');
  assert.ok(record>0);
  weight.writeUInt16BE(700,weight.readUInt32BE(record+8)+4);
  for(const [text,options,pattern] of [
    ['王明龘',{extendLine:false},/超出/],
    ['王龘',{fontBase64:weight.toString('base64')},/字重/],
    ['王龍',{fontBase64:sample('font-87/HarborFixtureRestricted.ttf').toString('base64')},/restricted/],
    ['王A',{},/书写系统/],['王明',{},/原字体已覆盖/],['王𠀀',{},/U\+20000/],
    ['王明\u0301',{},/组合字符/],
  ]){
    for(const invoke of [cmd=>preview(ast,cmd),cmd=>s.apply(cmd)])assert.throws(()=>invoke(command(target,text,options)),pattern);
    assert.equal(s.ast(),ast);
    assert.deepEqual(Buffer.from(s.serialize()),original);
  }
  const pair=recorded(ask(preview(ast,command(target,'王龘',{extendLine:false}))));
  assert.deepEqual(pair[0],old[0]);
  assert.deepEqual(pair[1].slice(0,5),['龘',[57,364],22,'0001',22550]);
  const middle=recorded(ask(preview(ast,command(target,'王龘明'))));
  assert.deepEqual(middle[0],old[0]);
  assert.deepEqual(middle[2],[old[1][0],[79,364],...old[1].slice(2)]);
  assert.equal(middle[1][4],22550);
  save('range',{old,pair,middle});
});

test('PDF-K-087 Agent appends only 龘 to 王明, undo redo and compare saved glyphs with MuPDF',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const query=async doc=>(await ctx.query(doc,'text',selector)).items;
  const before=await query(id),target=before[0].editTarget;
  const revision=(await ctx.send('document.status',{id})).revision;
  await ctx.tool('document_edit',{id,revision,edit:command(target)});
  const changed=check(await query(id));
  for(const direction of ['undo','redo']){
    await ctx.send('document.command',{id,direction});
    assert.deepEqual(recorded(await query(id)),direction==='undo'?old:changed);
  }
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const reopened=await ctx.send('document.open',{path,editor:true});
  const result=check(await query(reopened.id));
  assert.deepEqual(result,changed);
  assert.equal((await ctx.query(reopened.id,'text',{page:1})).items[0].text,'北京');
  const external=JSON.parse(execFileSync(verifier,['-c',`import pymupdf as m,sys,json
d=m.open(sys.argv[1])
p=d[1]
print(json.dumps([[chr(c[0]),c[1],*c[2]] for span in p.get_texttrace() for c in span["chars"]]))`,path],{encoding:'utf8'}));
  assert.deepEqual(external,[['王',2,35,56],['明',1,57,56],['龘',22550,79,56]]);
  copyFileSync(path,join(out,'fallback.pdf'));
  save('saved',{file,old,result,external,sha:sha(readFileSync(path))});
}));
