// Measure a cold P130 page and independent font-index resets. The filesystem
// probes and constructed fonts run only in a separate, untimed child.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {registerHooks,syncBuiltinESMExports} from 'node:module';
import {join,resolve,basename} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const [mode,tree,inputs,out]=process.argv.slice(2);
const sha=data=>createHash('sha256').update(data).digest('hex');
const runtime=root=>resolve(root,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const path=root=>pathToFileURL(join(runtime(root),'render/localFonts.js')).href;
const lock=root=>fs.readFileSync(join(root,'tree-lock.sha256'),'utf8').trim();

if(mode==='--worker'){
  const {resetPptxFontIndex,localFont}=await import(path(tree));
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(runtime(tree),'session.js')));
  const input=fs.readFileSync(join(inputs,'P130.pptx'));
  const result={input:sha(input),render:[],index:[]};
  const doc=open('P130.pptx',input);
  try{
    const query={view:'pptx-agent-page',selector:{page:3,width:960}};
    const frames=[];
    for(let i=0;i<5;i++){
      resetPptxFontIndex();
      const start=performance.now(),{bytes,metadata}=doc.preview(query);
      result.render.push(performance.now()-start);
      const {width,height,slideId,layoutHash,fontHash,incomplete,failures}=metadata;
      assert(bytes.length>1_000&&fontHash&&layoutHash);
      assert.equal(metadata.sha256,sha(bytes));
      const frame={width,height,slideId,layoutHash,fontHash,incomplete,failures,sha:metadata.sha256};
      if(i)assert.deepEqual(frame,frames[0]);
      frames.push(frame);
    }
    result.frame=JSON.stringify(frames[0]);result.first=result.render.slice(0,1);
    for(let i=0;i<16;i++){
      resetPptxFontIndex();
      const start=performance.now(),missing=localFont('Mokrew Never Installed Probe','normal');
      result.index.push(performance.now()-start);
      assert.equal(missing,undefined);
    }
  }finally{doc.close()}
  process.stdout.write(JSON.stringify({P130:result}));
}else if(mode==='--diagnostic'){
  // Compare the complete ordered alias and face mapping, including duplicate
  // aliases. Retain only the digest of system paths in the report.
  registerHooks({load(url,context,next){
    const source=next(url,context);
    if(url!==path(tree))return source;
    return {...source,source:Buffer.from(source.source).toString()+'\nexport const inspectAliases=()=>[...entries];\n'};
  }});
  const original={...fs},opened=new Map();
  let synthetic,enumerated,stats;
  fs.readdirSync=(folder,...args)=>{
    if(!synthetic)return original.readdirSync(folder,...args);
    if(enumerated)return [];
    enumerated=true;
    return [...synthetic.keys()].map(name=>({name,isFile:()=>true,isDirectory:()=>false}));
  };
  fs.openSync=(name,...args)=>{
    if(!stats)return original.openSync(name,...args);
    const fd=synthetic?-(stats.files+1):original.openSync(name,...args);
    stats.files++;opened.set(fd,synthetic?.get(basename(name)));return fd;
  };
  fs.closeSync=fd=>{opened.delete(fd);if(fd>=0)original.closeSync(fd)};
  fs.readSync=(fd,b,start,size,offset)=>{
    const data=opened.get(fd);
    const bytes=data?(offset<data.length?data.copy(b,start,offset,offset+size):0):original.readSync(fd,b,start,size,offset);
    if(stats&&opened.has(fd)){stats.reads++;stats.bytes+=bytes}
    return bytes;
  };
  syncBuiltinESMExports();
  const api=await import(path(tree));
  const inspect=()=>{
    stats={files:0,reads:0,bytes:0};
    api.resetPptxFontIndex();
    assert.equal(api.localFont('Mokrew Never Installed Probe','normal'),undefined);
    const entries=api.inspectAliases();
    assert.equal(opened.size,0);
    return {io:stats,aliases:entries.length,records:entries.reduce((sum,[,list])=>sum+list.length,0),digest:sha(JSON.stringify(entries))};
  };
  const system=inspect();
  // Only structural table fields needed by the family scanner.
  const face=(tables=2,offset=0,base=12+tables*16)=>{
    const raw=Buffer.alloc(Math.max(offset+12+tables*16,base+90));
    raw.writeUInt16BE(tables,offset+4);
    raw.write('name',offset+12);raw.writeUInt32BE(base,offset+20);raw.writeUInt32BE(26,offset+24);
    raw.write('OS/2',offset+28);raw.writeUInt32BE(base+26,offset+36);raw.writeUInt32BE(64,offset+40);
    raw.writeUInt16BE(1,base+2);raw.writeUInt16BE(18,base+4);raw.writeUInt16BE(3,base+6);
    raw.writeUInt16BE(1,base+12);raw.writeUInt16BE(8,base+14);
    Buffer.from('Test','utf16le').swap16().copy(raw,base+18);raw.writeUInt16BE(400,base+30);
    return raw;
  };
  const collection=face(2,512,32);
  collection.write('ttcf');collection.writeUInt32BE(2,8);collection.writeUInt32BE(512,12);collection.writeUInt32BE(512,16);
  const corrupt=face();corrupt.writeUInt32BE(524289,24);
  const beyond=face();beyond.writeUInt32BE(0xfffffffe,36);
  const duplicate=face(4);
  duplicate.write('name',44);duplicate.writeUInt32BE(0xfffffff0,52);
  duplicate.write('OS/2',60);duplicate.writeUInt32BE(0xfffffff0,68);
  const highBits=face();highBits[13]|=128;highBits[30]|=128;
  const duplicateInvalid=face(3);
  duplicateInvalid.copy(duplicateInvalid,44,12,28);
  duplicateInvalid.writeUInt32BE(0xfffffff0,20);
  const files=[face(),face(47),face(48),face(256),face(257),collection,corrupt,beyond,duplicate,highBits,duplicateInvalid,
    ...[0,1,11,12,16,20,43,44,69,70,133].map(n=>face().subarray(0,n)),collection.subarray(0,19)];
  synthetic=new Map(files.map((file,i)=>[i+'.ttf',file]));
  const samples=inspect();
  assert.equal(samples.aliases,1);assert.equal(samples.records,8);
  assert.deepEqual(api.inspectAliases()[0][1].map(x=>x.face),[0,0,0,0,0,1,0,0]);
  process.stdout.write(JSON.stringify({system,samples,lock:lock(tree)}));
}else{
  const pair=[mode,tree].map(root=>{
    const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--diagnostic',root],{encoding:'utf8'});
    assert.equal(child.status,0,child.stderr);
    return JSON.parse(child.stdout);
  });
  for(const group of ['system','samples'])for(const field of ['digest','aliases','records']){
    assert.equal(pair[0][group][field],pair[1][group][field]);
  }
  assert.notEqual(pair[0].lock,pair[1].lock);
  fs.writeFileSync(out+'.diagnostics.json',JSON.stringify(pair,null,2)+'\n');
  nativeStagePairs(import.meta.url,['input','frame']);
}
