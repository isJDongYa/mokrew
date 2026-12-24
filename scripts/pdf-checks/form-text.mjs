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
import { canvas } from './support/raster.mjs';
const {createCanvas,loadImage} = canvas;
import { numberedFormFixture } from '../pdf-form-text-fixture.mjs';
import { read, compile, engine, sha, sample, out, save } from './support/runtime.mjs';
import { raster } from './support/raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const build=sha(readFileSync(treeLock));
const text=(a,readOnly=false)=>read(a,{scope:'text',page:1,lastPage:2,glyphDetails:true},{readOnly}).items;
function state(a,expected){
  const items=text(a);
  assert.deepEqual(items.map(r=>r.text),[expected[0],expected[1],'SAME FOOTER',expected[2],'SAME FOOTER']);
  assert.ok(text(a,true).every(r=>!r.editTarget));
  assert.ok([items[2],items[4]].every(r=>!r.editTarget&&r.nativeEditRestriction==='shared-stream'));
  const calls=[items[0],items[1],items[3]].map(({text,x,y,transform,editTarget})=>{
    const {calls,leaf}=editTarget.formText;
    return {text,x,y,transform,operator:calls[0].operatorIndex,origin:calls[0].streamObjectNumber,
      path:calls.map(c=>[c.formName,c.formObjectNumber]),leaf:leaf.streamObjectNumber};
  });
  assert.deepEqual(calls.map(c=>[c.origin,c.operator]),[[7,2],[7,6],[8,2]]);
  return calls;
}
async function images(name,a){
  const [first,second]=await Promise.all([1,2].map(page=>raster(name,a,page,2)));
  const image=await loadImage(first);
  const ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  const region=(x,y,w,h)=>sha(ctx.getImageData(x*2,y*2,w*2,h*2).data);
  return {pageOne:sha(first),pageTwo:sha(second),left:region(52,90,148,52),right:region(264,90,148,52),
    footer:region(0,226,480,74)};
}
const outputs=[];
for(const nested of [false,true]){
  const {name,sha:original}=numberedFormFixture(nested);
  const input=sample(name);
  assert.equal(sha(input),original);
  const first=open(name,input),a=first.ast();
  const start=state(a,['CARD 417','CARD 417','CARD 417']);
  const image=await images(name,a);
  const [left,right]=text(a);
  const target=right.editTarget;
  const command={operation:'replaceText',pageNumber:1,target,flow:'preserve-position',replacements:[{start:7,end:8,text:'8'}]};
  const rejections=[];
  function reject(label,change){
    const copy=structuredClone(command);
    change(copy);
    assert.throws(()=>first.apply(copy),error=>{
      rejections.push({label,reason:error.message});
      return true;
    });
    assert.equal(first.ast(),a);
    assert.equal(first.cursor,0);
    assert.equal(sha(first.serialize()),original);
    assert.deepEqual(state(first.ast(),['CARD 417','CARD 417','CARD 417']),start);
  }
  reject('shared-page-stream',c=>{c.target={streamObjectNumber:9,streamGenerationNumber:0,operatorIndex:3,textOperandIndex:0}});
  reject('unqualified-form',c=>{c.target={streamObjectNumber:6,streamGenerationNumber:0,operatorIndex:3,textOperandIndex:0}});
  reject('leaf-without-call',c=>{c.target=c.target.formText.leaf});
  reject('sibling-path',c=>{c.target.formText.calls[0]=left.editTarget.formText.calls[0]});
  reject('unrelated-document',c=>{c.target.formText.leaf.documentId+=':foreign'});
  reject('old-child',c=>{c.target.formText.leaf.revision++});
  reject('wrong-child',c=>{c.target.formText.leaf.operatorIndex--});
  reject('wrong-operand',c=>{c.target.formText.leaf.textOperandIndex++});
  reject('wrong-page',c=>{c.pageNumber=2});
  if(nested)reject('wrong-parent',c=>{c.target.formText.calls[1].formName='Other'});
  assert.deepEqual(await images(name,a),image);
  first.apply(command);
  const b=first.ast();
  const second=state(b,['CARD 417','CARD 418','CARD 417']);
  const keys=read(b,{scope:'compilation'}).objects.map(i=>i.key).sort();
  assert.deepEqual(keys,nested?['11 0','12 0','3 0','7 0']:['10 0','3 0','7 0']);
  assert.deepEqual(start[0],second[0]);assert.deepEqual(start[2],second[2]);
  assert.notEqual(start[1].path[0][0],second[1].path[0][0]);
  assert.deepEqual(start[1].transform,second[1].transform);
  assert.throws(()=>first.apply(command));
  assert.equal(first.ast(),b);
  const painted=await images(name,b);
  for(const key of ['footer','pageTwo','left'])assert.equal(image[key],painted[key]);
  assert.notEqual(image.right,painted.right);
  assert.ok(first.undo());
  assert.equal(first.ast(),a);
  assert.equal(sha(compile(first.ast())),original);
  assert.ok(first.redo());assert.equal(first.ast(),b);
  const file=nested?'nested':'single';
  const saved=first.serialize();
  first.close();
  assert.deepEqual(saved.subarray(0,input.length),input);
  writeFileSync(join(out,file+'.pdf'),saved);
  const bytes=readFileSync(join(out,file+'.pdf'));
  const reopened=open(name,bytes);
  assert.deepEqual(state(reopened.ast(),['CARD 417','CARD 418','CARD 417']),second);
  assert.deepEqual(await images(name,reopened.ast()),painted);
  const again=text(reopened.ast())[0].editTarget;
  reopened.apply({operation:'replaceText',pageNumber:1,target:again,text:'CARD 419'});
  const next=state(reopened.ast(),['CARD 419','CARD 418','CARD 417']);
  assert.ok(reopened.undo()&&reopened.redo());
  const twice=reopened.serialize();reopened.close();
  writeFileSync(join(out,file+'-twice.pdf'),twice);
  const last=open(name,readFileSync(join(out,file+'-twice.pdf')));
  assert.deepEqual(state(last.ast(),['CARD 419','CARD 418','CARD 417']),next);
  last.close();
  assert.equal(sha(sample(name)),original);
  outputs.push({file,name,original,rejections,start,image,keys,second,painted,saved:sha(saved),next,twice:sha(twice)});
}
save('form-branches',{build,outputs});
console.log('Checked both form depths, unchanged shared streams and repeat editing after reopen.');
