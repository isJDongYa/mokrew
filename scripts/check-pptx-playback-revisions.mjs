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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

const path='regressions/pptx-88-picture-anchors-and-shared-assets.pptx';
const [fixtures,root]=process.argv.slice(2);
const input=readFileSync(join(fixtures,path));
mkdirSync(root,{recursive:true});
const hash=data=>createHash('sha256').update(data).digest('hex');
const s=open('gauge.pptx',input);
const other=open('second.pptx',input);
const request=(session,action,options)=>session.preview({view:'presentation-playback',action,...options});
const pin=()=>request(s,'start',{snapshot:s.preview().snapshot});
const asset=(binding,resource)=>hash(Buffer.from(request(s,'asset',{...binding,resource}).base64,'base64'));
const picture=()=>s.ast().presentation.slides[1].elements.find(v=>v.id==='5').resourceId;
const report={path,original:hash(input),build:buildId(),checks:[]};
function refused(action,expression,label){
  assert.throws(action,error=>{
    assert.match(error.message,expression);
    report.checks.push({label,error:error.message});
    return true;
  });
}
try{
  const old=s.ast(),start=pin(),original=picture();
  const view=pin();
  assert.notEqual(view.token,start.token);
  const before=asset(start,original);
  assert.equal(before,hash(s.readPreviewResource(original).bytes));
  const replacement='ppt/media/image5.png';
  const wanted=hash(s.readPreviewResource(replacement).bytes);
  assert.notEqual(before,wanted);
  refused(()=>request(other,'asset',{...start,resource:original}),/Expired/,'other document');
  assert.ok(s.apply({kind:'presentation.replaceImage',slideId:'257',shapeId:'5',imageResourceId:replacement}).changed);
  const after=s.ast();
  const next=pin();
  refused(()=>request(s,'asset',{...next,snapshot:start.snapshot,resource:original}),/Expired/,'mixed identities');
  refused(()=>request(s,'start',{snapshot:start.snapshot}),/Stale/,'superseded start');
  const edited=picture();
  assert.notEqual(original,edited);
  assert.equal(asset(next,edited),wanted);
  assert.equal(asset(start,original),before);
  assert.ok(s.undo());assert.equal(s.ast(),old);
  assert.equal(asset(next,edited),wanted);
  assert.ok(s.redo());assert.equal(s.ast(),after);
  const receipt=s.outputReceipt();
  const saved=s.serialize();
  writeFileSync(join(root,'saved.pptx'),saved);
  refused(()=>s.acceptSaved(other.outputReceipt()),/saved revision is stale/,'foreign save receipt');
  s.acceptSaved(receipt);
  refused(()=>s.acceptSaved(receipt),/saved revision is stale/,'consumed save receipt');
  assert.equal(asset(next,edited),wanted);
  assert.equal(asset(start,original),before);
  request(s,'stop',start);
  refused(()=>asset(start,original),/Expired/,'stopped');
  assert.equal(asset(view,original),before);
  for(const source of [view,next])request(s,'stop',source);
  const cold=open('saved.pptx',readFileSync(join(root,'saved.pptx')));
  try{
    refused(()=>request(cold,'asset',{...view,resource:original}),/Expired/,'reopened');
    const r=cold.ast().presentation.slides[1].elements.find(v=>v.id==='5').resourceId;
    assert.equal(hash(cold.readPreviewResource(r).bytes),wanted);
  }finally{cold.close()}
  report.resources={original,before,edited,wanted};
  report.snapshots=[start.snapshot,next.snapshot,s.preview().snapshot];
  report.sha=hash(saved);
  writeFileSync(join(root,'playback.json'),JSON.stringify(report,null,2)+'\n');
  console.log('Playback ownership verified',report.checks.length,'refusals');
}finally{s.close();other.close()}
