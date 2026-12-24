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
import { installed } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { engine, save, sha, sample, out, parse, read, compile } from './support/runtime.mjs';

const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const { pdfDictValue } = await installed('document/dist/pdf/syntax/pdfValueAccessors.js');
const { PdfSyntaxError } = await installed('document/dist/pdf/syntax/pdfSyntaxError.js');
const syntaxFile='pdf-36-lexical-objects-and-extensions.pdf';
const taggedFile='pdf-08-tagged-incremental.pdf';
const ref=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const entries=(ast,id)=>ast.model.resolve(ref(id)).entries;
const inspect=(ast,id)=>read(ast,{scope:'node',nodeId:'pdf:object:'+id+':0',depth:3}).node.value.entries;
const write=(file,data)=>{const target=join(out,file);writeFileSync(target,data);return readFileSync(target)};
function variant(bytes,before,after) {
  // Keep all xref offsets and stream lengths stable in deliberately malformed inputs.
  const start=bytes.indexOf(before,0,'latin1');
  assert.ok(start>=0 && after.length<=before.length);
  const input=Buffer.from(bytes);
  input.write(after.padEnd(before.length),start,'latin1');
  return input;
}
function versions(ast) {
  const {version,syntax}=read(ast,{scope:'overview'});
  const {headerVersion,catalogVersion,versionSource,revisionCount}=syntax;
  return [headerVersion,catalogVersion,version,versionSource,revisionCount];
}
const versionEdit=(ast,value)=>apply(ast,{objects:[{ref:ast.model.trailer.entries.Root,
  value:dict({...ast.model.catalog.entries,Version:name(value)})}]});

test('PDF-S01-001/002 live catalog declarations, retained history and reopened incremental version',()=>{
  const bytes=sample(syntaxFile),a=parse(bytes);
  assert.deepEqual(versions(a),['1.7','2.0','2.0','catalog',1]);
  const b=versionEdit(a,'1.5');
  assert.deepEqual(versions(b),['1.7','1.5','1.7','header',1]);
  assert.deepEqual(versions(a),['1.7','2.0','2.0','catalog',1]);
  const lower=write('catalog-lower.pdf',compile(b)),reopened=parse(lower);
  assert.ok(lower.subarray(0,bytes.length).equals(bytes));
  assert.deepEqual(versions(reopened),['1.7','1.5','1.7','header',2]);
  const source=sample(taggedFile);
  const base=variant(variant(source,'%PDF-2.0','%PDF-1.7'),'/Version /2.0','/Version /1.5');
  const prior=parse(write('tagged-before.pdf',base));
  const upgraded=versionEdit(prior,'2.0');
  assert.deepEqual(versions(upgraded),['1.7','2.0','2.0','catalog',2]);
  const saved=write('tagged-upgraded.pdf',compile(upgraded));
  assert.ok(saved.subarray(0,base.length).equals(base));
  const current=parse(saved),historical=parse(saved.subarray(0,base.length));
  assert.equal(current.model.xref.revisions[0].previousOffset,prior.model.xref.revisions[0].startOffset);
  assert.deepEqual(versions(current),['1.7','2.0','2.0','catalog',3]);
  assert.deepEqual(versions(prior),['1.7','1.5','1.7','header',2]);
  assert.deepEqual(versions(historical),versions(prior));
  assert.deepEqual(compile(historical),base);
  save('version',{source:sha(bytes),tagged:sha(source),lower:sha(lower),upgraded:sha(saved),
    original:versions(a),edited:versions(b),lowerReopened:versions(reopened),previous:versions(prior),
    history:versions(historical),preview:versions(upgraded),current:versions(current),historicalLength:base.length});
});

test('PDF-S01-009 odd nibble padding and exact invalid byte after separators',()=>{
  const source=sample(syntaxFile),ast=parse(source),original='<61\t62 6>';
  const hex=inspect(ast,8).OddHex;
  assert.equal(Buffer.from(hex,'latin1').toString('hex'),'616260');
  const token=ast.model.inspectObjectSyntax('8:0').tokens.find(t=>t.kind==='hex-string');
  assert.equal(source.toString('latin1',token.span.startOffset,token.span.endOffset),original);
  const rejected=[];
  for (const malformed of ['<g1\t62 6>','<61\t6z 6>','<61 62 !>','<61\r\n\0G>','<61\f62 \u00FF>']) {
    const bad=variant(source,original,malformed);
    const offset=source.indexOf(original)+malformed.search(/[^<>0-9A-Fa-f\x00\t\n\f\r ]/u);
    assert.throws(()=>parse(bad),error=>{
      assert.ok(error instanceof PdfSyntaxError);
      assert.equal(error.code,'invalid-syntax');
      assert.equal(error.offset,offset);
      rejected.push({malformed,offset,byte:bad[offset],message:error.message});
      return true;
    });
  }
  assert.deepEqual(compile(ast),source);
  save('hex',{source:sha(source),span:token.span,decodedHex:Buffer.from(hex,'latin1').toString('hex'),rejected});
});

test('PDF-S01-012 null dictionary values are absent while raw slots, array order and inheritance survive save',()=>{
  const source=sample(syntaxFile),original=parse(source);
  const originalPage=read(original,{scope:'page',page:1});
  assert.equal(originalPage.userUnit,1);
  const nullRef=ref(original.model.trailer.entries.Size);
  const root=entries(original,2),page=entries(original,3);
  const edit=apply(original,{objects:[
    {ref:nullRef,value:null},
    {ref:ref(2),value:dict({...root,Parent:null,Resources:page.Resources,Rotate:90,MediaBox:page.MediaBox})},
    {ref:ref(3),value:dict({...page,UserUnit:null,Resources:null,Rotate:nullRef,
      MediaBox:null,Probe:[false,null,'after',nullRef,7]})}
  ]});
  const evidence=[];
  function check(ast) {
    const raw=entries(ast,3),page=read(ast,{scope:'page',page:1});
    const value=key=>pdfDictValue(ast.model.objects,ast.pages[0].dict,key);
    assert.equal(raw.UserUnit,null);
    assert.equal(value('UserUnit'),value('Missing'));
    assert.equal(value('Rotate'),undefined);
    assert.equal(raw.Rotate.objectNumber,nullRef.objectNumber);
    assert.equal(page.userUnit,originalPage.userUnit);
    assert.equal(page.rotation,90);
    for (const attribute of ['MediaBox','Resources','Rotate'])
      assert.equal(ast.model.getPages()[0].inheritance.attributes[attribute].inherited,true);
    assert.deepEqual(raw.Probe,[false,null,'after',nullRef,7]);
    assert.deepEqual(inspect(ast,3).Probe,[false,null,'after',nullRef,7]);
    const text=read(ast,{scope:'text'}).items.map(t=>t.text);
    assert.deepEqual(text,['Harbor syntax reference']);
    evidence.push({probe:raw.Probe,rotation:page.rotation,userUnit:page.userUnit,text,
      absent:value('UserUnit')===undefined,source:ast.model.getPages()[0].inheritance.attributes});
  }
  check(edit);
  const bytes=write('null-entries.pdf',compile(edit));
  assert.ok(bytes.subarray(0,source.length).equals(source));
  check(parse(bytes));
  for (const value of [0,-1,name('Invalid')])
    assert.throws(()=>apply(original,{objects:[{ref:ref(3),value:dict({...page,UserUnit:value})}]}),/positive number/u);
  assert.deepEqual(compile(original),source);
  save('dictionary',{source:sha(source),saved:sha(bytes),absent:originalPage.userUnit,evidence});
});
