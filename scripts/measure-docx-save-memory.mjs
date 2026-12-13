// node --expose-gc scripts/measure-docx-save-memory.mjs [output-directory]
// Each operation runs in a fresh process. maxRSS is a process high-water
// mark. A zero increase means the prior high was not exceeded.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const path=fileURLToPath(import.meta.url);
const dir=resolve(process.argv[2]??'tmp/docx-core');
mkdirSync(dir,{recursive:true});
const hash=v=>createHash('sha256').update(v).digest('hex');
const name='multi-image.docx';
const read=(root,file)=>readFileSync(join(root,file));
const stage=label=>({label,peakKiB:process.resourceUsage().maxRSS,...process.memoryUsage()});

function exercise(folder,scenario) {
  const input=read(folder,name),image=read(folder,'replacement.png');
  const sourceHash=hash(input),s=open(name,input);
  const receipts=[];
  const target=s.ast().word.blocks.find(b=>b.type==='paragraph'&&b.text?.length>2&&!b.runs.some(r=>r.image));
  const change={kind:'word.editTextSelection',paragraphId:target.id,startOffset:1,endOffset:1,text:'测'};
  if(scenario==='character')s.apply(change);
  if(scenario==='image')s.apply({kind:'word.replaceImage',drawingId:'1',fileName:'replacement.png',
    mimeType:'image/png',base64:image.toString('base64')});
  const counters={};
  const events=channel('mokrew.docx.engine');
  const record=({stage:name})=>{
    counters[name]=(counters[name]??0)+1;
    if(['compile-archive','compile-parts','reuse-media','reuse-parts'].includes(name))receipts.push(stage(name));
  };
  global.gc();
  const before=stage('before');
  events.subscribe(record);
  let saved;
  try{saved=s.save()}finally{events.unsubscribe(record)}
  const after=stage('saved');
  assert.equal(s.state().dirty,false);
  const outputHash=hash(saved);
  assert.equal(outputHash===sourceHash,scenario==='passthrough');
  if(scenario==='character')assert.equal(counters['reuse-media'],5);
  if(scenario==='image')assert.ok(counters['reuse-media']>=4);
  const inflate=counters['inflate-media']??0;
  events.subscribe(record);
  try{assert.equal(hash(s.serialize()),outputHash)}finally{events.unsubscribe(record)}
  assert.equal(counters['inflate-media']??0,inflate);
  s.close();
  const cold=open(name,saved);
  const text=cold.read({scope:'paragraph',id:target.id}).word.text;
  assert.equal(text,scenario==='character'?target.text.slice(0,1)+'测'+target.text.slice(1):target.text);
  const drawings=cold.read({scope:'drawings',limit:100}).word.items;
  const paths=drawings.filter(i=>i.resourceId).map(i=>[i.id,i.resourceId,hash(cold.readPart(i.resourceId))]);
  const sources=unzipSync(input);
  assert.equal(paths.length,5);
  for(const [id,,digest] of paths)assert.equal(digest,hash(scenario==='image'&&id==='1'?image:sources['word/media/image'+id+'.png']));
  cold.close();
  writeFileSync(join(folder,scenario+'.docx'),saved);
  global.gc();
  return {scenario,sourceHash,outputHash,inputBytes:input.length,outputBytes:saved.length,before,after,receipts,
    increaseKiB:after.peakKiB-before.peakKiB,afterClose:stage('after cold read and close'),counters,paths};
}

function checkFailure(input){
  const broken=Buffer.from(input);
  const header=broken.indexOf(Buffer.from('word/media/image5.png'))-30;
  assert.equal(broken.readUInt32LE(header),0x04034b50);
  const offset=header+30+broken.readUInt16LE(header+26)+broken.readUInt16LE(header+28);
  broken[offset+10]^=0x80;
  const s=open(name,broken);
  const p=s.ast().word.blocks.find(b=>b.type==='paragraph'&&b.text?.length>2&&!b.runs.some(r=>r.image));
  s.apply({kind:'word.editTextSelection',paragraphId:p.id,startOffset:1,endOffset:1,text:'测'});
  const state=s.state(),current=s.ast();
  for(let i=0;i<2;i++){
    assert.throws(()=>s.save(),e=>e.code==='docx-invalid-resource'&&e.part==='word/media/image5.png');
    assert.deepEqual(s.state(),state);
    assert.equal(s.ast(),current);
    assert.equal(state.dirty,true);
  }
  assert.ok(s.undo());
  s.close();
  return {invalidPart:'word/media/image5.png',retries:1,acknowledged:false,undo:true};
}
if(process.argv[3]){
  console.log(JSON.stringify(exercise(dir,process.argv[3])));
}else{
  assert.ok(process.env.MOKREW_TEST1_DIR,'Set MOKREW_TEST1_DIR');
  const output=mkdtempSync(join(dir,'save-memory-'));
  console.log(join(output,'results.json'));
  const samples=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx');
  const original=readdirSync(samples).find(f=>f.startsWith('docx-24-')&&f.endsWith('.docx'));
  const data=read(samples,original),parts=unzipSync(data);
  const {createCanvas}=await import('@napi-rs/canvas');
  const canvas=createCanvas(1024,768),ctx=canvas.getContext('2d');
  let seed=253;
  function raster(){
    const pixels=ctx.createImageData(1024,768);
    for(let i=0;i<pixels.data.length;i++){
      seed=(Math.imul(seed,1664525)+1013904223)>>>0;
      pixels.data[i]=i%4===3?255:seed>>>24;
    }
    ctx.putImageData(pixels,0,0);
    return canvas.toBuffer('image/png');
  }
  const images=Object.keys(parts).filter(key=>/^word\/media\/image\d+\.png$/.test(key));
  assert.equal(images.length,5);
  for(const key of images)parts[key]=raster();
  const input=zipSync(parts,{level:6,mtime:new Date(2020,0,1)});
  writeFileSync(join(output,name),input);
  writeFileSync(join(output,'replacement.png'),raster());
  const results=[];
  for(const scenario of ['passthrough','character','image']){
    const child=spawnSync(process.execPath,['--expose-gc',path,output,scenario],{encoding:'utf8'});
    assert.equal(child.status,0,child.stderr);
    const item=JSON.parse(child.stdout);
    results.push(item);
    console.log(scenario,item.increaseKiB,'KiB high-water growth');
  }
  const failure=checkFailure(input);
  assert.equal(hash(data),hash(read(samples,original)));
  writeFileSync(join(output,'results.json'),JSON.stringify({original,sha256:hash(data),results,failure},null,2));
}
