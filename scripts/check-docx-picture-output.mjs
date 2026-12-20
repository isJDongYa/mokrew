import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'node:fs';
import {join,resolve,dirname} from 'node:path';
import {unzipSync} from 'fflate';
import {atomicWriteNew} from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';
import {saveWordPictures} from '../dist/tree/node_modules/@mokrew/growth.documents/dist/word-pictures.js';

const fixture=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/docx/docx-01-operations-handbook.docx');
const resource='word/media/image1.png',png=Buffer.from(unzipSync(fs.readFileSync(fixture))[resource]);
const root=resolve(process.argv[2]??'tmp/word-picture-output');
fs.mkdirSync(root,{recursive:true});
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
  for(const item of [{name:'../test.png'},{name:'file.jpg'},{name:'bad.png',raster:'YWN0dWFsbHkgdGV4dA=='},{name:'file.exe',raster:png.toString('base64')}]){
    await assert.rejects(stage(d,[entries[0],{...item,resource}]),/图片|扩展名/u);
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
