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
const checkFiles = documentCheck('docx', 'picture-output');
import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'node:fs';
import {join,dirname} from 'node:path';
import {unzipSync} from 'fflate';
const { atomicWriteNew } = await installed('storage/dist/index.js');
const { saveWordPictures } = await installed('growth.documents/dist/word-pictures.js');

const fixture=join(checkFiles.fixtures,'docx-01-operations-handbook.docx');
const resource='word/media/image1.png',png=Buffer.from(unzipSync(fs.readFileSync(fixture))[resource]);
const root=checkFiles.output;

const folder=()=>fs.mkdtempSync(join(root,'output-'));
const stage=(directory,pictures,verify=()=>{},write=atomicWriteNew)=>saveWordPictures({...fs,atomicWriteNew:write},
  directory,{pictures,directory:true},path=>{assert.equal(dirname(path),directory);return path},
  async id=>{assert.equal(id,resource);return {mime:'image/png',base64:png.toString('base64')}},verify);
const entries=['A.png','a.png','A.png'].map(name=>({resource,name}));

test('picture export preserves existing files and disambiguates names before writing',async()=>{
  const d=folder(),existing=join(d,'A.png');
  fs.writeFileSync(existing,'keep');
  const result=await stage(d,entries);
  assert.equal(fs.readFileSync(existing,'utf8'),'keep');
  assert.equal(new Set(result.paths.map(path=>path.toLowerCase())).size,3);
  for(const path of result.paths)assert.deepEqual(fs.readFileSync(path),png);
});

test('rejected names or a mismatching file type leave no partial output',async()=>{
  const d=folder();
  const invalidRaster='导出图片格式应为 PNG 或 JPEG，且与扩展名相符。';
  for(const [item,message] of [
    [{name:'../test.png'},'无效的导出文件名。'],
    [{name:'file.jpg'},'图片原格式与扩展名不一致。'],
    [{name:'bad.png',raster:'YWN0dWFsbHkgdGV4dA=='},invalidRaster],
    [{name:'file.exe',raster:png.toString('base64')},invalidRaster],
  ]){
    await assert.rejects(stage(d,[entries[0],{...item,resource}]),{message});
    assert.deepEqual(fs.readdirSync(d),[]);
  }
});

test('a stale document cancels export between reads and file creation',async()=>{
  const d=folder();let valid=true;
  await assert.rejects(stage(d,entries,()=>{if(!valid)throw new Error('expired')},(path,bytes)=>{
    atomicWriteNew(path,bytes);valid=false;
  }),/expired/u);
  assert.deepEqual(fs.readdirSync(d),[]);
});

test('a destination created by another writer survives a later file conflict',async()=>{
  const d=folder();let count=0;
  await assert.rejects(stage(d,entries,()=>{},(path,bytes)=>{
    if(++count===2)fs.writeFileSync(path,'existing');atomicWriteNew(path,bytes);
  }));
  const files=fs.readdirSync(d);assert.equal(files.length,1);
  assert.equal(fs.readFileSync(join(d,files[0]),'utf8'),'existing');
});

const printed=(folder,pictures,verify=()=>{},write=atomicWriteNew)=>saveWordPictures({...fs,atomicWriteNew:write},
  folder,{copy:'word-page-images',pictures,directory:true},path=>{assert.equal(dirname(path),folder);return path},
  async()=>assert.fail('printed pages do not refer to embedded image resources'),verify);
const page=name=>({name,raster:png.toString('base64')});
test('page PNGs get distinct names without changing occupied files',async()=>{
  const dest=folder(),existing=join(dest,'First.png');fs.writeFileSync(existing,'prior');
  const result=await printed(dest,[page('First.png'),page('First.png')]);
  assert.equal(fs.readFileSync(existing,'utf8'),'prior');
  assert.deepEqual(result.paths,[join(dest,'First-2.png'),join(dest,'First-3.png')]);
  for(const path of result.paths)assert.deepEqual(fs.readFileSync(path),png);
});
test('page image export rejects non-PNG bytes, path components, excess sheets and invalidated revisions',async()=>{
  const dest=folder();
  const oversized=Buffer.from(png);oversized.writeUInt32BE(32768,16);
  for(const [invalid,message] of [
    [page('../original.png'),'无效的导出文件名。'],
    [page('bad.docx'),'输出页面需要 PNG 图片。'],
    [{name:'bad.png',raster:'YWJj'},'导出图片格式应为 PNG 或 JPEG，且与扩展名相符。'],
    [{name:'too-tall.png',raster:oversized.toString('base64')},'输出页面的 PNG 图片尺寸无效。'],
  ]){
    await assert.rejects(printed(dest,[page('valid.png'),invalid]),{message});
    assert.deepEqual(fs.readdirSync(dest),[]);
  }
  await assert.rejects(printed(dest,Array.from({length:41},()=>page('extra.png'))),/40/);
  let valid=true;
  await assert.rejects(printed(dest,[page('first.png'),page('second.png')],()=>{if(!valid)throw new Error('expired')},
    (path,bytes)=>{atomicWriteNew(path,bytes);valid=false}),/expired/);
  assert.deepEqual(fs.readdirSync(dest),[]);
});
