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
import assert from 'node:assert/strict';
import test from 'node:test';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { setup, save, sha, sample, out } from './support/runtime.mjs';

const mixed='pdf-ui-mixed-native-ocr-line-20261211.pdf';
test('PDF-KQ-019 remove a single OCR line, revoke old cursors and keep surviving line ids isolated by page',()=>setup(async({open,query,send,tool,project})=>{
  const {id,path}=await open(mixed);
  const status=()=>send('document.status',{id});
  const history=direction=>send('document.command',{id,direction});
  const change=async edit=>tool('document_edit',{id,revision:(await status()).revision,edit});
  const layer=entry=>({operation:'writeOcrTextLayer',pages:[entry]});
  const recognize=async page=>(await send('document.preview',{id,view:'ocr',page,languages:['en-US']})).content;
  const drop=async(page,candidateId,lineId,key=id)=>
    (await send('document.preview',{id:key,view:'ocr-drop-candidate',page,candidateId,lineId})).content;
  const read=(page,args={})=>query(id,'ocr-candidates',{page,...args});
  const native=async key=>(await query(key,'text-sources',{sourceType:'native',page:1})).items.map(item=>item.text);
  const hidden=async key=>(await query(key,'text-sources',{sourceType:'ocr-hidden',page:1})).items.map(item=>item.text);
  const original=sample(mixed);
  const invisibleFixture='comparison-53-verapdf-a4-font-invisible.pdf';
  const invisible=await open(invisibleFixture);
  const filter=async (key,sourceType)=>(await query(key,'text-sources',{page:1,sourceType})).items;
  const hiddenControl=await filter(invisible.id,'invisible');
  assert.equal(hiddenControl.map(item=>item.text).join('').trim(),'Hello World');
  assert.ok(hiddenControl.every(item=>item.sourceType==='invisible' && !item.editTarget));
  assert.equal((await filter(invisible.id,'ocr-hidden')).length,0);
  const protectedCopy=join(project,'restricted-scan.pdf');
  await send('document.pdfProtect',{id,path:protectedCopy,method:'password',permissions:['content'],
    userPassword:'reader-for-test',ownerPassword:'test-preview-only',encryptMetadata:true,revision:(await status()).revision});
  const locked=await send('document.open',{path:protectedCopy,editor:true,password:'reader-for-test'});
  await change({operation:'duplicatePage',pageNumber:1,position:2});
  const originalText=await native(id),before=await status();
  const one=await recognize(1),two=await recognize(2);
  const first=await read(1,{limit:1}),other=await read(2);
  assert.equal(first.total,2);
  assert.deepEqual(one.runs.map(row=>[row.lineId,row.text]),[[0,'SCANNED BRAVO'],[1,'NATIVE ALPHA']]);
  assert.equal(two.candidateId,other.candidateId);
  await assert.rejects(drop(1,one.candidateId,0,locked.id),/不允许识别/u);
  await assert.rejects(drop(2,one.candidateId,0),/已变更/u);
  await assert.rejects(drop(1,one.candidateId,81),/未找到/u);
  const updated=await drop(1,one.candidateId,0);
  const later=await read(1);
  assert.notEqual(updated.candidateId,one.candidateId);
  assert.equal(later.candidateId,updated.candidateId);
  assert.equal(later.total,1);
  assert.equal(later.items[0].lineId,1);
  assert.equal(later.items[0].text,'NATIVE ALPHA');
  assert.doesNotMatch(JSON.stringify(later),/SCANNED BRAVO/u);
  assert.deepEqual(await read(2),other);
  await assert.rejects(drop(1,one.candidateId,1),/已变更/u);
  await assert.rejects(read(1,{limit:1,cursor:first.nextCursor}),/已变更|版本不符/u);
  await assert.rejects(read(1,{candidateId:one.candidateId}),/已变更/u);
  await assert.rejects(change(layer(one)),/失效/u);
  await assert.rejects(change(layer({...one,candidateId:updated.candidateId})),/不一致/u);
  assert.deepEqual(await native(id),originalText);
  assert.deepEqual(await hidden(id),[]);
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(path),original);
  const selected={...one,candidateId:updated.candidateId,runs:[one.runs[1]]};
  await change(layer(selected));
  const verify=async key=>{
    assert.deepEqual(await native(key),originalText);
    assert.deepEqual(await hidden(key),['NATIVE ALPHA']);
    const picture=await filter(key,'image');
    assert.ok(picture.length && picture.every(item=>item.sourceType==='image' && !item.text));
    assert.equal((await filter(key,'invisible')).length,0);
    const complete=(await query(key,'text-sources',{page:1})).items;
    for(const sourceType of ['image','native','ocr-hidden'])
      assert.deepEqual(await filter(key,sourceType),complete.filter(item=>item.sourceType===sourceType));
    for(const page of [1,2])assert.equal((await query(key,'ocr-candidates',{page})).stage,'none');
    assert.equal((await query(key,'search',{query:'SCANNED BRAVO'})).items.length,0);
  };
  await verify(id);
  await history('undo');
  assert.deepEqual(await hidden(id),[]);
  for(const page of [1,2])assert.equal((await read(page)).stage,'none');
  await history('redo');await verify(id);
  await tool('document_save',{id,revision:(await status()).revision});
  const bytes=readFileSync(path);
  writeFileSync(join(out,'ocr-one-line.pdf'),bytes);
  await send('document.discard',{id});
  const reopened=await send('document.open',{path,editor:true});
  await verify(reopened.id);
  save('source-types',{invisibleFixture,digest:sha(sample(invisibleFixture)),hiddenControl,
    saved:sha(bytes),filtered:await Promise.all(['native','invisible','ocr-hidden','image'].map(type=>filter(reopened.id,type)))});
  save('ocr-drop',{mixed,source:sha(original),saved:sha(bytes),page1:one.candidateId,page2:two.candidateId,
    first:first.items[0],surviving:later.items[0],updated,originalText,hidden:await hidden(reopened.id)});
}));
