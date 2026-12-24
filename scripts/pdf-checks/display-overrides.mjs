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
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
import * as files from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
const {create} = await installed('growth.document.pdf/dist/format.js');
import { out, sample, sha, save, read, engine } from './support/runtime.mjs';
import { fallbackFixture } from '../pdf-font-fallback-fixture.mjs';
const {readPdfAstOperation}=await engine('document/pdfDocumentAst');
const base={product:'standard',version:'1',purpose:'display',platform:'macos',language:'zh-CN',fonts:'local'};
const custom={...base,product:'local-proof'};
const pack={target:custom,missingFont:'reject-substitution',transparency:'compose-page',
  output:'transparent-paper',evidence:'local display specimen, no external application tested'};
const app=profiles=>create({context:async()=>canvas},files,processes,undefined,undefined,profiles);
assert.throws(()=>app([{...pack,target:base}]));
assert.throws(()=>app([pack,pack]));
assert.throws(()=>app([{...pack,evidence:''}]));
const driver=app([pack]);
const name='arch07-R417-6664a25f.pdf';
async function open(id){
  await driver.open({id,name:id,path:join(out,id),bytes:sample(id),cursor:0,cleanCursor:0,history:[]});
  return driver.get(id).native;
}
const doc=await open(name),ast=doc.ast(),state=doc.state();
const nodeId=read(ast,{scope:'text',page:1}).items[0].editTarget.nodeId;
const held=readPdfAstOperation(ast,nodeId);
assert.ok(held.operation&&held.contentAst);
const report={sources:[name,fallbackFixture].map(file=>({file,sha:sha(sample(file))})),policies:[],samples:[],nodeId};
const policy=async target=>{
  const result=await driver.project(name,{view:'document-policy',target});
  report.policies.push(result);
  return result.decisions;
};
const ordinary=await policy(base),local=await policy(custom);
assert.deepEqual(local.filter(x=>x.basis==='observed').map(x=>x.rule),['missing-font','transparency','output']);
assert.deepEqual(local.filter(x=>x.basis!=='observed'),ordinary.filter(x=>!['missing-font','transparency'].includes(x.rule)));
for(const key of ['version','fonts','language','platform','product']){
  assert.deepEqual(await policy({...custom,[key]:'other'}),ordinary);
}
assert.deepEqual(await policy({...custom,purpose:'print'}),await policy({...base,purpose:'print'}));
function verify(){
  assert.equal(doc.ast(),ast);
  assert.deepEqual(doc.state(),state);
  const next=readPdfAstOperation(ast,nodeId);
  assert.equal(next.operation,held.operation);
  assert.equal(next.contentAst,held.contentAst);
}
const request=(id,target,scale)=>driver.project(id,{view:'pdf-display-tile',target,page:1,scale,
  tile:{x:0,y:0,width:200,height:120}});
for(const [target,scale] of [[base,1],[custom,1],[base,2],[custom,2],[base,1]]){
  const tile=await request(name,target,scale);
  const img=await canvas.loadImage(Buffer.from(tile.bytes)),ctx=canvas.createCanvas(img.width,img.height).getContext('2d');
  ctx.drawImage(img,0,0);
  const alpha=ctx.getImageData(0,0,1,1).data[3];
  const selected=target===custom;
  assert.equal(alpha,selected?0:255);
  assert.equal(tile.composition,selected?'page':'tile');
  assert.equal(tile.transforms.userToSurface[0],scale);
  assert.equal(tile.cacheHit,false);
  verify();
  report.samples.push({scale,target,alpha,composition:tile.composition,bitmap:tile.bitmap,sha:sha(tile.bytes)});
}
assert.equal(report.samples[0].sha,report.samples.at(-1).sha);
for(const printBox of ['mediaBox','cropBox']){
  const sheet=await driver.project(name,{view:'workbench',page:1,pageLimit:1,print:true,printBox,printComments:false});
  verify();
  const first=sheet.pages[0].textItems[0];
  assert.equal(first.astSelection.nodeId,nodeId);
  report.samples.push({printBox,page:[sheet.pages[0].width,sheet.pages[0].height],nodeId});
}
const missing=await open(fallbackFixture);
const proof=await driver.project(fallbackFixture,{view:'workbench',page:1,pageLimit:1});
const font=proof.pages[0].textItems.find(v=>v.fontSource==='system-substitute');
assert.ok(font);
const before=sha((await request(fallbackFixture,base,1)).bytes);
await assert.rejects(request(fallbackFixture,custom,1),/替代字体/);
assert.equal(sha((await request(fallbackFixture,base,1)).bytes),before);
assert.equal(sha(missing.serialize()),sha(sample(fallbackFixture)));
assert.equal(sha(doc.serialize()),sha(sample(name)));
report.retained={contentIdentity:true,operationIdentity:true,font:font.fontName,preview:before};
save('overrides',report);
