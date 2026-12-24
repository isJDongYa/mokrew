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
import { canvas as surfaceKit } from './support/raster.mjs';
import { setup, save, sha, out, sample, fixtures, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { writeFileSync, readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
const { createCanvas } = surfaceKit;

test('PDF-K-161/162/165/166/167/169 real Vision, detached proposals, changed image, versioned correction and text-only layer',()=>setup(async({send,open,query,tool})=>{
  const filename='pdf-ui-mixed-native-ocr-line-20261211.pdf';
  const {id,path}=await open(filename);
  const status=()=>send('document.status',{id});
  const preview=async request=>(await send('document.preview',{id,...request})).content;
  const recognize=()=>preview({view:'ocr',page:1,languages:['en-US']});
  const text=async()=> (await query(id,'text',{page:1})).items;
  const suggestions=(options={})=>query(id,'ocr-candidates',{page:1,...options});
  const change=async edit=>tool('document_edit',{id,revision:(await status()).revision,edit});
  const layer=pages=>({operation:'writeOcrTextLayer',pages});
  const initial=await status();
  const original=await text();
  assert.equal((await suggestions()).stage,'none');
  const raw=await recognize();
  const first=await suggestions({limit:1});
  assert.deepEqual(raw.runs.map(r=>r.text),['SCANNED BRAVO','NATIVE ALPHA']);
  assert.ok(raw.coverage.skippedNative>=2);
  assert.equal(first.candidateId,raw.candidateId);
  assert.equal(first.items[0].text,'SCANNED BRAVO');
  assert.ok(first.items[0].words?.length && first.items[0].confidence>0);
  assert.equal(first.details.engine,'Apple Vision');
  assert.equal(first.stage,'unconfirmed');
  assert.equal(first.sourceType,'ocr-candidate');
  assert.equal(first.nativeEditable,false);
  assert.equal(first.compiled,false);
  const sources=await query(id,'text-sources',{page:1});
  assert.ok(sources.items.some(i=>i.sourceType==='image'));
  assert.ok(!sources.items.some(i=>i.sourceType==='ocr-candidate'));
  assert.equal((await suggestions({limit:1,cursor:first.nextCursor})).items[0].text,'NATIVE ALPHA');
  assert.deepEqual(await text(),original);
  assert.equal((await query(id,'search',{query:'SCANNED'})).items.length,0);
  assert.deepEqual(await status(),initial);
  const editable=(await query(id,'objects',{page:1})).items.find(o=>o.type==='image').item;
  const blank=createCanvas(editable.width,editable.height);
  const ctx=blank.getContext('2d');
  ctx.fillStyle='#fff';
  ctx.fillRect(0,0,blank.width,blank.height);
  await send('document.pdfEdit',{id,revision:initial.revision,edit:{operation:'replaceImageOccurrence',pageNumber:1,
    imageName:editable.name,target:editable.editTarget,mimeType:'image/png',dataBase64:blank.toBuffer('image/png').toString('base64')}});
  assert.equal((await suggestions()).stage,'none');
  await assert.rejects(change(layer([raw])),/识别建议已失效/u);
  const replaced=await recognize();
  const changed=await suggestions();
  assert.notEqual(changed.details.inputSha256,first.details.inputSha256);
  assert.deepEqual(replaced.runs.map(r=>r.text),['NATIVE ALPHA']);
  assert.deepEqual(readFileSync(path),sample(filename));
  await send('document.command',{id,direction:'undo'});
  const rerun=await recognize();
  const rerunDetails=await suggestions();
  assert.equal(rerunDetails.details.inputSha256,first.details.inputSha256);
  assert.notEqual(rerun.candidateId,first.candidateId);
  await assert.rejects(suggestions({limit:1,cursor:first.nextCursor}),/建议已变更|版本不符/u);
  await assert.rejects(change(layer([raw])),/识别建议已失效/u);
  const corrected='SCANNED 0042';
  rerun.runs[0].text=corrected;
  assert.equal((await suggestions()).items[0].text,'SCANNED BRAVO');
  const invalid=structuredClone(rerun);
  invalid.runs[0].rect[0]+=2;
  await assert.rejects(change(layer([invalid])),/范围不一致/u);
  await change(layer([rerun]));
  const expected=['NATIVE ALPHA',corrected,'NATIVE ALPHA','NATIVE END'];
  const verify=async()=>{
    const content=await text();
    assert.deepEqual(content.map(item=>item.text),expected);
    assert.equal(content[1].source,'ocr');
    assert.equal(content[1].ocrCorrected,true);
    assert.equal(content[2].ocrCorrected,false);
    assert.deepEqual((await query(id,'text',{sourceType:'native'})).items.map(r=>r.text),['NATIVE ALPHA','NATIVE END']);
    assert.deepEqual((await query(id,'text',{sourceType:'ocr-hidden'})).items.map(r=>r.text),[corrected,'NATIVE ALPHA']);
    const mixed=await query(id,'text-sources',{page:1});
    assert.ok(mixed.items.some(i=>i.sourceType==='image'));
    assert.deepEqual(mixed.items.filter(i=>i.sourceType==='ocr-hidden').map(i=>i.text),[corrected,'NATIVE ALPHA']);
    assert.equal(content[1].glyphOutlineStatus,'not-painted');
    assert.equal((await query(id,'search',{query:corrected})).items.length,1);
    assert.equal((await suggestions()).stage,'none');
  };
  await verify();
  const second=await recognize();
  second.runs[0].text=corrected;
  await change(layer([second]));
  await verify();
  for(const direction of ['undo','redo']){
    await send('document.command',{id,direction});
    await verify();
  }
  await send('document.save',{id});
  const file=join(out,'real-vision-layer.pdf');
  writeFileSync(file,readFileSync(path));
  const proof=JSON.parse(execFileSync(verifier,['-c',String.raw`import pymupdf,hashlib,sys,json
with pymupdf.open(sys.argv[1],filetype='pdf') as before,pymupdf.open(sys.argv[2]) as after:
    raster=lambda page:hashlib.sha256(page.get_pixmap(matrix=pymupdf.Matrix(2,2)).samples).hexdigest()
    assert raster(before[0])==raster(after[0])
    text=after[0].get_text()
    assert text.count('SCANNED 0042')==1 and text.count('NATIVE ALPHA')==2
    assert 'SCANNED BRAVO' not in text
    print(json.dumps(dict(raster=raster(after[0]),text=text)))`,join(fixtures,filename),file],{encoding:'utf8'}));
  save('ocr',{filename,source:sha(sample(filename)),output:sha(readFileSync(path)),first,changed:changed.details,rerun:rerunDetails,proof});
}));
