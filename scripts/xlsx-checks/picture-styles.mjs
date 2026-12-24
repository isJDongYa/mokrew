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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'picture-styles');

const name='xlsx-97-native-worksheet-images.xlsx',source=readFileSync(join(checkFiles.fixtures,name));
const sheetId='workbook:sheet:1';
const drawing=doc=>doc.ast().worksheets.get(sheetId).drawings;
const media=bytes=>Object.fromEntries(Object.entries(unzipSync(bytes)).filter(([path])=>path.startsWith('xl/media/'))
  .map(([file,data])=>[file,createHash('sha256').update(data).digest('hex')]));
const baseline=media(source);
const options={preview:false};
const apply=(s,appearance,drawingId=drawing(s)[0].id)=>s.apply({kind:'sheet.setDrawingAppearance',sheetId,drawingId,appearance});
const verify=async(s,label,check)=>{
  const expected=drawing(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    assert.deepEqual(media(bytes),baseline);
    const reopened=open(name,bytes,options);
    try{
      assert.deepEqual(drawing(reopened),expected);
      const schema=await reopened.validateSchema({paths:[expected[0].drawingPartPath]});
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      check(expected[0].tree);
      writeFileSync(join(checkFiles.output,label+'-'+mode+'.xlsx'),bytes);
    }finally{reopened.close()}
  }
};
for(const family of ['transitional','strict'])test('Picture changes keep shared resources and preserve drawing colors in '+family,async()=>{
  const doc=open(name,source,options);
  try{
    if(family==='strict')doc.apply({kind:'document.setConformance',conformance:family});
    const start=drawing(doc);
    for(const mode of ['grayscale','mono','wash','auto']){
      const change={picture:{mode,transparent:'#EB3C34',brightness:.1},strokeTheme:'accent1',lineWidth:2,effect:{kind:'glow',amount:6,color:'#255E91'}};
      const before=drawing(doc);
      apply(doc,change);
      const after=drawing(doc);
      assert.deepEqual(after.slice(1),start.slice(1));
      doc.undo();assert.deepEqual(drawing(doc),before);doc.redo();assert.deepEqual(drawing(doc),after);
      await verify(doc,family+'-'+mode,tree=>{
        assert.equal(tree.picture.mode,mode==='auto'?undefined:mode);
        assert.equal(tree.picture.brightness,.1);assert.equal(tree.picture.transparent,'#EB3C34');
        assert.equal(tree.stroke,'#156082');assert.equal(tree.effects[0].kind,'glow');
        assert.equal(tree.lineWidth,2);
      });
    }
    apply(doc,{picture:{mode:'auto',transparent:null,brightness:0},effect:{kind:'clear'},stroke:'none'});
    await verify(doc,family+'-reset',tree=>{
      assert.equal(tree.picture,undefined);assert.equal(tree.stroke,undefined);assert.ok(!tree.effects?.length);
    });
  }finally{doc.close()}
});
test('Invalid changes and incompatible targets do not publish a revision',()=>{
  const doc=open(name,source,options);
  const state=doc.state(),ast=doc.ast();
  try{
    for(const picture of [{mode:'other'},{brightness:1.2},{brightness:NaN},{transparent:'#12ab'},{mask:true},{}]){
      assert.throws(()=>apply(doc,{picture}));
      assert.equal(doc.ast(),ast);assert.deepEqual(doc.state(),state);
    }
    assert.throws(()=>apply(doc,{strokeTheme:'none'}));
    assert.throws(()=>apply(doc,{picture:{mode:'grayscale'}},drawing(doc)[2].id));
    assert.equal(doc.ast(),ast);assert.deepEqual(doc.state(),state);
    assert.deepEqual(Buffer.from(doc.serialize()),source);
  }finally{doc.close()}
});
