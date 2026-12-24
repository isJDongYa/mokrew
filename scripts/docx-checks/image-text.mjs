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
const checkFiles = documentCheck('docx', 'image-text');
import assert from 'node:assert/strict';
import {existsSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {spawn} from 'node:child_process';
import {createCanvas} from '@napi-rs/canvas';
const { create } = await installed('growth.document.docx/dist/format.js');
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { imageRecognition } = await installed('document/dist/canvas/imageRecognition.js');
const { wordImageOrder } = await installed('growth.document.docx/dist/ui/word-image-order.js');
const { wordPasteCommands } = await installed('growth.document.docx/dist/ui/word-clipboard.js');
import {imageSample,excerpt,bulletin} from '../docx-image-text-fixtures.mjs';

const out=checkFiles.output;

const save=(name,data)=>writeFileSync(join(out,name),data,{flag:'wx'});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const trim=rows=>rows.map(row=>row.replace(/\s+/gu,''));
const record={samples:[]};
const id='ocr',blank=createBlankDocx();
const open=(format,bytes=blank)=>format.open({id,name:'recognition.docx',bytes,history:[],cursor:0,cleanCursor:0});
const read=async format=>(await format.project(id,{view:'workbench'})).word.blocks;
let launched=0;
const recognition=imageRecognition((...args)=>{launched++;return spawn(...args)},existsSync);
const missing=create();
await open(missing);
try{
  assert.deepEqual(await missing.project(id,{view:'ocr-languages'}),{available:false,languages:[]});
  await assert.rejects(missing.project(id,{view:'screenshot-ocr',pngBase64:'invalid'}),/unavailable/u);
}finally{missing.close(id)}
const engine=create(undefined,{},recognition);
await open(engine);
try{
  const status=await engine.project(id,{view:'ocr-languages'});
  assert.ok(status.available&&status.languages.includes('zh-Hans')&&status.languages.includes('en-US'));
  record.languages=status.languages;
  const png=imageSample().toBuffer('image/png');
  const wrong=Buffer.from(png);wrong[15]=0;
  const large=Buffer.from(png);large.writeUInt32BE(65536,16);
  const zero=Buffer.from(png);zero.writeUInt32BE(0,20);
  const good={view:'screenshot-ocr',pngBase64:png.toString('base64')};
  const prior=launched;
  for(const v of [undefined,'INVALID',wrong,large,zero,'X'.repeat(16_000_001)]){
    const pngBase64=Buffer.isBuffer(v)?v.toString('base64'):v;
    await assert.rejects(engine.project(id,{...good,pngBase64}),/PNG|smaller image/u);
  }
  await assert.rejects(engine.project(id,{...good,languages:['invalid']}),/languages/u);
  await assert.rejects(engine.project(id,{...good,access:{id:'limited',scopes:['body']}}),{code:'DOCUMENT_SCOPE_DENIED'});
  await assert.rejects(engine.project(id,good,AbortSignal.abort()),{name:'AbortError'});
  assert.equal(launched,prior);
  const start=await read(engine);
  for(const columns of [false,true]){
    const source=imageSample(columns),label=columns?'columns':'extract';
    const original=source.toBuffer('image/png');save(label+'.png',original);
    const crop=columns?source:createCanvas(source.width,408);
    if(!columns)crop.getContext('2d').drawImage(source,0,-136);
    const region=crop.toBuffer('image/png');save(label+'-selected.png',region);
    const pngBase64=region.toString('base64'),aspect=crop.width/crop.height;
    const {lines}=await engine.project(id,{view:'screenshot-ocr',pngBase64});
    const text=wordImageOrder(lines,aspect);
    assert.deepEqual(trim(text.text.split('\n')),trim(columns?bulletin:excerpt));
    assert.equal(text.columns,columns?2:1);
    assert.deepEqual(wordImageOrder([...lines].reverse(),aspect),text);
    assert.equal(sha(source.toBuffer('image/png')),sha(original));
    if(columns){
      const byRow=wordImageOrder(lines,aspect,false);
      assert.deepEqual(trim(byRow.text.split('\n')),trim([bulletin[0],...bulletin.slice(1,4).map((t,i)=>t+bulletin[i+4])]));
      const footer={text:'Final line',rect:[.05,.03,.86,.08],confidence:1};
      assert.equal(wordImageOrder([footer,...lines],aspect).text,text.text+'\nFinal line');
      assert.equal(wordImageOrder(lines.slice(0,1),aspect).columns,1);
    }
    record.samples.push({label,original:sha(original),region:sha(region),lines,text});
  }
  assert.deepEqual(await read(engine),start);
  assert.equal(sha(await engine.serialize(id,true)),sha(blank));
  const expected=record.samples.flatMap(s=>s.text.text.split('\n'));
  expected[1]='Harbor 309';
  const commands=await wordPasteCommands({plain:expected.join('\n')},'plain',{paragraphId:start[0].id,startOffset:0,endOffset:0},[]);
  engine.apply(id,{kind:'document.batch',commands});
  const check=async format=>assert.deepEqual((await read(format)).map(p=>[p.type,p.text]),expected.map(t=>['paragraph',t]));
  await check(engine);
  assert.ok(engine.undo(id));assert.deepEqual(await read(engine),start);
  assert.ok(engine.redo(id));await check(engine);
  const bytes=await engine.serialize(id,false);
  save('reviewed.docx',bytes);record.saved=sha(bytes);
  const cold=create();await open(cold,bytes);
  try{await check(cold)}finally{cold.close(id)}
  save('recognition.json',JSON.stringify(record,null,2)+'\n');
  console.log('Verified local recognition, crop, layout, source separation, correction, history, and reload.',expected.length,record.saved);
}finally{engine.close(id)}
