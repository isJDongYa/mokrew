import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createOfficeFileAttachment } from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/embeddedFile.js';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { docxArchiveBudget } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/opc/archiveLimits.js';

const root = resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
if (output) mkdirSync(output, {recursive:true});
const sample = name => readFileSync(join(root,'__echoink_document_fixtures__','docx',name+'.docx'));
const blank = sample('docx-86-empty-paper'); // D133
const interleaved = sample('docx-41-interleaved-ledger'); // D058
const ledger = sample('docx-41-package-ledger'); // D061
const main = 'word/document.xml';
const manifest = '[Content_Types].xml';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const events = channel('mokrew.docx.engine');
const pack = parts => zipSync(parts,{mtime:new Date('2000-01-01T00:00:00Z')});
const records = [];

function rejected(bytes, options, expected, abortAt) {
  const hash = digest(bytes);
  const tmp = mkdtempSync(join(output ?? tmpdir(),'docx-open-'));
  const saved = process.env.TMPDIR;
  const file = join(tmp,'original.docx');
  writeFileSync(file,bytes);
  const stages=[];
  const listener = ({stage}) => {
    stages.push(stage);
    if (stage===abortAt) options.controller.abort(new Error('cancelled'));
  };
  let published;
  process.env.TMPDIR=tmp;
  events.subscribe(listener);
  try {
    assert.throws(()=>{
      published=open(file,bytes,{archiveLimits:options.archiveLimits,signal:options.controller?.signal});
    },error=>{
      if (expected instanceof RegExp) assert.match(error.message,expected);
      else assert.equal(error.category??error.code,expected);
      records.push({hash,limit:options.archiveLimits,abortAt,message:error.message,stage:error.stage});
      return true;
    });
    assert.equal(published,undefined);
    assert.ok(!stages.includes('publish'));
    if (abortAt) assert.ok(stages.includes(abortAt));
    assert.deepEqual(readdirSync(tmp),['original.docx']);
    assert.equal(digest(bytes),hash);
    assert.equal(digest(readFileSync(file)),hash);
  } finally {
    events.unsubscribe(listener);
    if(saved===undefined) delete process.env.TMPDIR;
    else process.env.TMPDIR=saved;
    rmSync(tmp,{recursive:true,force:true});
  }
}
function accepted(bytes,archiveLimits) {
  const session=open('input.docx',bytes,{archiveLimits});
  assert.equal(session.state().dirty,false);
  assert.equal(session.state().revision,0);
  assert.ok(session.read({scope:'body'}).word.items.length);
  assert.equal(digest(session.serialize()),digest(bytes));
  session.close();
}
function boundary(bytes,key,actual) {
  // Load below the configured limit, at the limit, then just above it.
  accepted(bytes,{[key]:actual+1});
  accepted(bytes,{[key]:actual});
  rejected(bytes,{archiveLimits:{[key]:actual-1}},'docx-resource-limit');
}
function stats(bytes) {
  const data=Object.values(unzipSync(bytes));
  return {maxEntries:data.length,maxParts:data.length,maxCompressedBytes:bytes.length,
    maxPartUncompressedBytes:Math.max(...data.map(v=>v.length)),
    maxTotalUncompressedBytes:data.reduce((sum,v)=>sum+v.length,0)};
}

test('SV-15 use the effective DOCX archive budget and check each independent boundary',()=>{
  console.log('effective DOCX limits',JSON.stringify(docxArchiveBudget()));
  for (const [key,value] of Object.entries(stats(blank))) boundary(blank,key,value);
  let ratio=0;
  unzipSync(blank,{filter(info){
    ratio=Math.max(ratio,info.originalSize/info.size); return false;
  }});
  boundary(blank,'maxCompressionRatio',Math.ceil(ratio));
  for (const bad of [{maxEntries:0},{maxParts:-1},{maxParts:1.5},{maxNestedDepth:-1},{maxNestedDepth:0.5}]) {
    rejected(blank,{archiveLimits:bad},/safe integer/u);
  }
});

test('PK-11 D058 and D061 logical bytes, missing piece, duplicate, missing terminator, mixed representations',()=>{
  const ordinary=open('ordinary.docx',ledger);
  const split=open('interleaved.docx',interleaved);
  for (const name of [main,manifest]) assert.deepEqual(split.readPart(name),ordinary.readPart(name));
  assert.deepEqual(split.read({scope:'body'}).word.items,ordinary.read({scope:'body'}).word.items);
  split.apply({kind:'word.insertParagraph',text:'分片重组后续写'});
  const saved=split.serialize();
  assert.ok(open('roundtrip.docx',saved).read({scope:'body'}).word.items.some(b=>b.preview==='分片重组后续写'));
  if(output) writeFileSync(join(output,'D058-edited.docx'),saved);
  const piece=main+'/[1].piece';
  for (const [mutate,expected] of [
    [parts=>delete parts[piece],/word\/document.xml.*missing index 1/u],
    [parts=>{parts[main+'/[1].last.piece']=parts[piece];},/word\/document.xml.*duplicate index 1/u],
    [parts=>delete parts[main+'/[2].last.piece'],/word\/document.xml.*missing last piece/u],
    [parts=>{parts[main]=ordinary.readPart(main);},/mixes whole and interleaved.*word\/document.xml/u],
  ]) {
    const parts=unzipSync(interleaved);
    mutate(parts);
    rejected(pack(parts),{},expected);
  }
});
test('PK-11 / SV-15 reversed physical order counts bytes once and applies limits after reassembly',()=>{
  const parts=unzipSync(blank);
  const whole=strToU8(strFromU8(parts[main]).replace('<w:body>',' '.repeat(600)+'<w:body>'));
  delete parts[main];
  const bytes=pack({...parts,[main+'/[1].last.piece']:whole.slice(500),[main+'/[0].piece']:whole.slice(0,500)});
  assert.deepEqual(Buffer.from(open('pieces.docx',bytes).readPart(main)),Buffer.from(whole));
  boundary(bytes,'maxPartUncompressedBytes',whole.length);
  boundary(bytes,'maxParts',3);
  boundary(bytes,'maxEntries',4);
  boundary(bytes,'maxTotalUncompressedBytes',stats(bytes).maxTotalUncompressedBytes);
});

function embedded(payload,ole=false) {
  const parts=unzipSync(blank);
  const extension=ole?'bin':'docx';
  const type=ole?'application/vnd.openxmlformats-officedocument.oleObject':'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  parts[manifest]=strToU8(strFromU8(parts[manifest]).replace('</Types>',
    '<Default Extension="'+extension+'" ContentType="'+type+'"/></Types>'));
  parts['word/embeddings/child.'+extension]=ole?createOfficeFileAttachment('child.docx',payload):payload;
  return pack(parts);
}
test('SV-15 nested package and OLE Package payload share a cumulative budget, including siblings',()=>{
  const inner=embedded(blank,true), outer=embedded(inner);
  boundary(outer,'maxNestedDepth',2);
  accepted(blank,{maxNestedDepth:0});
  rejected(inner,{archiveLimits:{maxNestedDepth:0}},'docx-resource-limit');
  for (const key of ['maxEntries','maxParts','maxTotalUncompressedBytes']) {
    boundary(outer,key,stats(outer)[key]+stats(inner)[key]+stats(blank)[key]);
    const siblings=pack({...unzipSync(embedded(blank)),'word/embeddings/second.docx':blank});
    boundary(siblings,key,stats(siblings)[key]+2*stats(blank)[key]);
  }
  // The nested member is larger than its compressed package in the parent.
  const child=unzipSync(blank);
  child[main]=strToU8(strFromU8(child[main]).replace('<w:body>',' '.repeat(6000)+'<w:body>'));
  const nested=embedded(pack(child));
  assert.ok(stats(nested).maxPartUncompressedBytes<child[main].length);
  boundary(nested,'maxPartUncompressedBytes',child[main].length);
  accepted(embedded(strToU8('opaque local data'),true),{maxNestedDepth:0});
});
test('SV-15 cancel before read, inside a nested archive and during XML loading without a partial session',()=>{
  const controller=new AbortController();
  controller.abort(new Error('cancelled'));
  rejected(blank,{controller},/cancelled/u);
  for(const stage of ['nested-archive','read-xml']){
    const bytes=embedded(blank);
    rejected(bytes,{controller:new AbortController()},/cancelled/u,stage);
    accepted(bytes,{maxNestedDepth:1});
  }
  if(output) writeFileSync(join(output,'limits.json'),JSON.stringify({defaults:docxArchiveBudget(),records},null,2));
});
