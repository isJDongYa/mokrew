// node --expose-gc scripts/measure-docx-retention.mjs <test1 copy> <output dir>
import assert from 'node:assert/strict';
import { crc32 } from 'node:zlib';
import { readFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { setImmediate as nextTurn } from 'node:timers/promises';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

if (!global.gc || !process.argv[2] || !process.argv[3]) throw new Error('Run with --expose-gc, a sample copy and a report directory');
const input=resolve(process.argv[2],'__echoink_document_fixtures__','docx'), output=resolve(process.argv[3]);
const original=readFileSync(join(input,'docx-72-berth-route.png'));
const name='docx-23-valve-marker-pictures.docx',bytes=readFileSync(join(input,name));
const word=n=>{const u=Buffer.alloc(4);u.writeUInt32BE(n);return u};
function image(n){
  const chunk=Buffer.concat([Buffer.from('tEXtNote\0'),Buffer.alloc(1024*1024,n+65)]);
  return Buffer.concat([original.subarray(0,-12),word(chunk.length-4),chunk,word(crc32(chunk)),original.subarray(-12)]);
}
const sessions=[],nodes=[],samples=[];
const inspect=()=>({liveSnapshots:nodes.filter(ref=>ref.deref()).length,...process.memoryUsage()});
async function collect(){
  for(let step=0;step<3;step++){await nextTurn();global.gc()}
  return inspect();
}
function exercise(){
  const s=open(name,bytes,{maxUndoEntries:2,maxUndoResourceBytes:3*1024*1024});
  const resource=()=>s.readPreviewResource(s.read({scope:'drawings',id:'1'}).word.item.resourceId).bytes;
  nodes.push(new WeakRef(s.ast()));
  for(let i=0;i<6;i++){
    s.apply({kind:'word.replaceImage',drawingId:'1',fileName:'stage-'+i+'.png',mimeType:'image/png',base64:image(i).toString('base64')});
    nodes.push(new WeakRef(s.ast()));
    assert.deepEqual(resource(),image(i));
  }
  assert.equal(s.historyUsage().undo,2);
  assert.ok(s.undo());assert.deepEqual(resource(),image(4));
  assert.ok(s.undo());assert.deepEqual(resource(),image(3));assert.equal(s.undo(),false);
  assert.ok(s.redo());assert.ok(s.redo());assert.deepEqual(resource(),image(5));
  const held=s.historyUsage();
  assert.equal(held.retainedBytes,image(1).length*2);
  s.close();
  sessions.push(s); // the caller may keep a closed session handle
  assert.equal(s.historyUsage().retainedBytes,0);
  return held;
}
const baseline=await collect();
for(let i=0;i<8;i++){
  const held=exercise();
  const after=await collect();
  samples.push({held,closedSessions:sessions.length,after});
}
mkdirSync(output,{recursive:true});
writeFileSync(join(output,'retention.json'),JSON.stringify({baseline,samples},null,2));
assert.ok(samples.every(row=>row.after.liveSnapshots===0),'closed handles still keep document snapshots');
assert.ok(samples.at(-1).after.arrayBuffers-baseline.arrayBuffers<2*image(0).length,'media retained after close');
console.log('DOCX-K-249',sessions.length,'closed handles,',nodes.length,'snapshots released, buffer delta',
  samples.at(-1).after.arrayBuffers-baseline.arrayBuffers);
