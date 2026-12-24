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
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { read, engine, compile, sha, sample, out, save } from './support/runtime.mjs';
import { raster, environmentBonds } from './support/raster.mjs';

const build=sha(readFileSync(treeLock));
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const text=(ast,page=1)=>read(ast,{scope:'text',page,glyphDetails:true,fontDiagnostics:true},{environmentBonds}).items;
function details({text,x,y,width,fontSize,fontName,transform,fontSource,sourceCodes,advances}){
  return {text,x,y,width,fontSize,fontName,transform,fontSource,sourceCodes,advances};
}
const checkHistory=(s,edit)=>{
  const root=s.ast(),before=sha(compile(root));
  assert.ok(s.apply(edit).changed);
  const next=s.ast();
  assert.ok(s.undo());assert.equal(s.ast(),root);
  assert.equal(sha(compile(s.ast())),before);
  assert.ok(s.redo());assert.equal(s.ast(),next);
};
const persist=(s,fn)=>{
  const file=join(out,fn);
  writeFileSync(file,s.serialize());s.close();
  const bytes=readFileSync(file);
  return {session:open(fn,bytes,{environmentBonds}),saved:sha(bytes)};
};
{
  const name='pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf';
  const bytes=sample(name),s=open(name,bytes,{environmentBonds}),root=s.ast();
  const [first]=text(root),peer=text(root,2).map(details);
  assert.equal(first.text,'北京');
  const replace=value=>({operation:'replaceText',pageNumber:1,target:first.editTarget,text:value});
  let reason;
  assert.throws(()=>s.apply(replace('北界')),error=>{
    reason=error.message;
    return /U\+754C/.test(reason);
  });
  assert.equal(s.ast(),root);assert.equal(s.cursor,0);assert.equal(sha(s.serialize()),sha(bytes));
  checkHistory(s,replace('京北'));
  const after=details(text(s.ast())[0]);
  assert.deepEqual(after.sourceCodes,first.sourceCodes.toReversed());
  assert.deepEqual(after.advances,first.advances.toReversed());
  assert.equal(after.text,'京北');assert.equal(after.width,first.width);
  assert.deepEqual(after.transform,first.transform);
  const {session,saved}=persist(s,'subset.pdf');
  assert.deepEqual(details(text(session.ast())[0]),after);
  assert.deepEqual(text(session.ast(),2).map(details),peer);
  checkHistory(session,{...replace('北京'),target:text(session.ast())[0].editTarget});
  assert.deepEqual(details(text(session.ast())[0]),details(first));
  session.close();
  save('subset',{build,name,original:sha(bytes),saved,reason,before:details(first),after,peer});
}
{
  const name='pdf-87-native-replacement-font.pdf';
  const data=sample(name),s=open(name,data,{environmentBonds});
  checkHistory(s,{operation:'duplicatePage',pageNumber:1,position:2});
  const original=s.ast(),before=text(original),control=text(original,2).map(details);
  const font=sample('font-87/HarborFixtureEditable.ttf');
  const image=async a=>sha(await raster(name,a,2,2));
  const untouched=await image(original);
  checkHistory(s,{operation:'replaceTextWithFont',pageNumber:1,target:before[0].editTarget,start:5,end:13,
    replacement:{text:'中文',fontBase64:font.toString('base64')}});
  const changed=text(s.ast()).map(details);
  assert.deepEqual(changed.map(r=>r.text),['LEFT ','中文',' RIGHT','Unchanged footer']);
  const [left,added,right,footer]=changed;
  for(const r of [left,right]){
    for(const key of ['fontName','fontSize','y'])assert.equal(r[key],before[0][key]);
    assert.deepEqual(r.transform.slice(0,4),before[0].transform.slice(0,4));
  }
  assert.equal(left.x,before[0].x);
  assert.notEqual(added.fontName,left.fontName);
  assert.deepEqual(footer,details(before[1]));
  assert.deepEqual(text(s.ast(),2).map(details),control);
  assert.equal(await image(s.ast()),untouched);
  const {session,saved}=persist(s,'added.pdf');
  assert.deepEqual(text(session.ast()).map(details),changed);
  assert.deepEqual(text(session.ast(),2).map(details),control);
  assert.equal(await image(session.ast()),untouched);
  session.close();
  save('added',{build,name,original:sha(data),saved,font:sha(font),before:before.map(details),changed,control,untouched});
}
console.log('Verified glyph identity, advance, reverse encoding and local font insertion.');
