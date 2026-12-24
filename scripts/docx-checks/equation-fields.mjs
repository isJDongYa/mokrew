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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'equation-fields');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {samples,equations,input} from '../docx-equation-field-cases.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { wordEquationField } = await installed('growth.document.docx/dist/engine/docxRuntime/wordEquationField.js');

const [name]=samples;
const bytes=readFileSync(join(checkFiles.fixtures,name));
const values=equations.map(([,text])=>text);
const read=(s,mode,updated)=>{
  const rows=s.read({scope:'fields',limit:100}).word.items;
  assert.deepEqual(rows.map(f=>f.instruction),equations.map(([code])=>'EQ '+code));
  assert.deepEqual(rows.map(f=>f.intrinsic?.text),values);
  assert.deepEqual(rows.map(f=>f.result),values.map(v=>!updated || !v?'OLD':mode==='simple'?v:''));
  assert.equal(rows.at(-1).locked,true);
  for(const [i,f] of rows.entries()){
    const detail=s.read({scope:'fields',id:f.id}).word.field;
    assert.equal(detail.hasCachedResult,!updated || !values[i] || mode==='simple');
    assert.deepEqual(detail.intrinsic,f.intrinsic);
    assert.equal(f.representation,mode);
    if(f.intrinsic)assert.equal(detail.equation.name,'oMath');
  }
  const root=s.read({scope:'fields',id:rows[2].id}).word.field.equation.children[0];
  assert.equal(root.name,'rad');
  assert.equal(root.children.find(n=>n.name==='e').children[0].name,'f');
};
for(const mode of ['simple','complex'])test('EQ '+mode+' retains code and nested math across history and publication',async()=>{
  const s=open(name,input(bytes,mode));
  try{
    read(s,mode,false);
    const prior=await s.validateSchema();
    assert.deepEqual(prior.issues.map(issue=>[issue.part,issue.xpath]),[['word/settings.xml','/w:settings/w:zoom']]);
    const before=s.serialize();
    const result=s.apply({kind:'word.refreshFields',report:true,locale:'zh-CN'});
    read(s,mode,true);
    assert.equal(result.diagnostics.at(-1).reason,'field-locked');
    assert.equal(result.diagnostics.at(-2).reason,'field-equation-preserved');
    assert.match(result.diagnostics.at(-2).message,/保留/u);
    s.undo();read(s,mode,false);assert.deepEqual(s.serialize(),before);
    s.redo();read(s,mode,true);
    const other=open(name,s.serializeForSave());
    try{
      read(other,mode,true);
      const schema=await other.validateSchema();
      assert.deepEqual(schema.issues,prior.issues);
      assert.equal(schema.issueCount,prior.issueCount);
      assert.equal(other.apply({kind:'word.refreshFields'}).changed,false);
    }finally{other.close()}
  }finally{s.close()}
});
test('Malformed, unsupported, enclosed and oversize instructions keep their source cache',()=>{
  for(const source of ['\\f(,4)','\\r(,x','\\f(1,2)\\','\\b()','\\o\\ac(○,A)','\\f(1,\\x(b))','\\f(1,2))',
    '\\f(1,'.repeat(40)+'2'+')'.repeat(40),'\\f(1,2)'.repeat(600)])
    assert.equal(wordEquationField('EQ '+source),undefined);
  assert.equal(wordEquationField('eQ \\F ( π,\\R(,δ))').text,'π/(√(δ))');
});
