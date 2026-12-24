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
const checkFiles = documentCheck('docx', 'glyph-effects');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const file='docx-01-operations-handbook.docx';
const data=readFileSync(join(checkFiles.fixtures,file));
const paragraphId='word:para:E0000000';
const read=s=>s.read({scope:'paragraph',id:paragraphId,explainFormat:true}).word.runs;
const edit=(s,format)=>s.apply({kind:'word.setRunFormat',paragraphId,startOffset:1,endOffset:5,format});
const format={
  glyphShadow:{color:'#96354F',direction:135,distance:3.25,blur:1.5,alpha:.75},
  glyphGlow:{color:'#7879CF',radius:2.75,alpha:.625},
  glyphReflection:{distance:4.5,alpha:.55,extent:.75},
  glyphFill:{color:'#9F5511',endColor:'#4BB835',angle:45,transparency:20},
  glyphOutline:{color:'#193953',width:1.75},
};
test('isolated run effects use point and angle units through undo, redo, independent removal and reopen',()=>{
  const s=open(file,data),before=read(s);
  edit(s,format);
  const runs=read(s);
  assert.deepEqual(runs.map(r=>r.text),['北','湾观测站','运行手册']);
  for(const [key,value] of Object.entries(format)){
    assert.deepEqual(runs[1][key],value);
    assert.equal(runs[0][key],undefined);assert.equal(runs[2][key],undefined);
  }
  assert.ok(s.undo());assert.deepEqual(read(s),before);
  assert.ok(s.redo());assert.deepEqual(read(s),runs);
  const out=s.save(),xml=strFromU8(unzipSync(out)['word/document.xml']);
  for(const name of ['shadow','glow','reflection','textFill','textOutline'])assert.equal(xml.match(new RegExp('<w14:'+name+'[ >]','gu'))?.length,1);
  for(const pair of ['dist="41275"','dir="8100000"','blurRad="19050"','rad="34925"','ang="2700000"','endPos="75000"','stA="55000"','dist="57150"']){
    assert.ok(xml.includes('w14:'+pair),pair);
  }
  const cold=open(file,out);assert.deepEqual(read(cold),runs);
  edit(cold,{glyphShadow:false});
  const remaining=read(open(file,cold.save()))[1];
  for(const key of Object.keys(format))assert.deepEqual(remaining[key],key==='glyphShadow'?undefined:format[key]);
});
for(const [key,patch] of [
  ['glyphGlow',{radius:-.01}],['glyphGlow',{color:'#123456XX'}],['glyphGlow',{alpha:2}],
  ['glyphReflection',{distance:Infinity}],['glyphReflection',{extent:1.01}],['glyphReflection',{extra:true}],
  ['glyphShadow',{direction:360}],['glyphShadow',{distance:-4}],['glyphShadow',{blur:NaN}],['glyphFill',{angle:-30}],
])test('reject invalid '+key+' '+Object.keys(patch)[0]+' before changing the selection',()=>{
  const s=open(file,data),before=read(s);
  assert.throws(()=>edit(s,{[key]:{...format[key],...patch}}),/format|finite|parameter|number/iu);
  assert.deepEqual(read(s),before);assert.equal(s.undo(),false);
});
