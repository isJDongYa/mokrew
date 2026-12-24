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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'archive-limits');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createOfficeFileAttachment } = await installed('document/dist/opc/ooxml/embeddedFile.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { docxArchiveBudget } = await installed('growth.document.docx/dist/engine/docxRuntime/opc/archiveLimits.js');

const root = checkFiles.root;
const output = checkFiles.output;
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

const drawing = 'docx-23-valve-marker-pictures';
async function extendedInput(kind, count) {
  const parts = unzipSync(sample(drawing));
  if (kind === 'pixels') {
    const {createCanvas} = await import('@napi-rs/canvas');
    const canvas = createCanvas(2048, count), pen = canvas.getContext('2d');
    for (let row = 0; row < count; row++) {
      pen.fillStyle = 'rgb(' + [row % 256, row % 127, row % 223].join(',') + ')';
      pen.fillRect(0, row, 2048, 1);
    }
    parts['word/media/image1.png'] = canvas.toBuffer('image/png');
    return parts;
  }
  const p = text => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>';
  const row = '<w:tr>' + ('<w:tc>' + p('Cell 行') + '</w:tc>').repeat(2) + '</w:tr>';
  const ref = '<w:p><w:fldSimple w:instr="REF Station"><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>';
  let body = p('Stable input');
  if (kind === 'characters') body += p('AB中文'.repeat(count / 4));
  if (kind === 'rows') body += '<w:tbl><w:tblGrid>' + '<w:gridCol w:w="2000"/>'.repeat(2) + '</w:tblGrid>' + row.repeat(count) + '</w:tbl>';
  if (kind === 'sections') body += '<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr></w:p>'.repeat(count);
  if (kind === 'fields') body += '<w:p><w:bookmarkStart w:id="7" w:name="Station"/><w:r><w:t>Gate</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>' + ref.repeat(count);
  parts[main] = strToU8(strFromU8(parts[main]).replace(/<w:body>[\s\S]*?<\/w:body>/u, '<w:body>' + body + '<w:sectPr/></w:body>'));
  return parts;
}
const dimensions = {characters:131072, rows:1000, sections:128, fields:256, pixels:1024, history:160, cycles:16};
for (const [kind, start] of Object.entries(dimensions)) for (const count of [start, 2 * start]) {
  test('cancel and retry, undo and reopen with ' + count + ' ' + kind, async () => {
    const original = digest(sample(drawing));
    const parts = await extendedInput(kind, count), bytes = pack(parts), initial = digest(bytes);
    rejected(bytes, {controller:new AbortController()}, /cancelled/u, 'read-xml');
    rejected(bytes, {archiveLimits:{maxCompressedBytes:bytes.length - 1}}, 'docx-resource-limit');
    const file = drawing + '.docx';
    const doc = open(file, bytes);
    let cold;
    const check = session => {
      const {blocks, sections, fields} = session.ast().word;
      if (kind === 'characters') assert.equal(blocks[1].text.length, count);
      if (kind === 'rows') assert.equal(blocks.find(b => b.type === 'table').rows.length, count);
      if (kind === 'sections') assert.equal(sections.length, count + 1);
      if (kind === 'fields') {
        assert.equal(fields.length, count);
        assert.ok(fields.every(f => f.result === 'Gate'));
      }
      if (kind === 'pixels') {
        const image = 'word/media/image1.png';
        assert.equal(digest(session.readPreviewResource(image).bytes), digest(parts[image]));
      }
    };
    try {
      doc.read({scope:'digest'});
      if (kind === 'cycles') for (let i = 0; i < count; i++) open(file, bytes).close();
      if (kind === 'fields') doc.apply({kind:'word.refreshFields', report:true});
      check(doc);
      const before = doc.ast(), status = doc.state();
      const target = before.word.blocks.find(b => b.type === 'paragraph' && b.text);
      const edit = {kind:'word.editTextSelection', paragraphId:target.id, startOffset:0, endOffset:0, text:'文'};
      const signal = AbortSignal.abort(new Error('cancel-command'));
      assert.throws(() => doc.apply(edit, {signal}), /cancel-command/u);
      assert.strictEqual(doc.ast(), before);
      assert.deepEqual(doc.state(), status);
      const edits = kind === 'history' ? count : 1;
      for (let i = 0; i < edits; i++) doc.apply(edit);
      for (let i = 0; i < edits; i++) assert.ok(doc.undo());
      assert.strictEqual(doc.ast(), before);
      for (let i = 0; i < edits; i++) assert.ok(doc.redo());
      cold = open(file, doc.save());
      check(cold);
      assert.ok(cold.ast().word.blocks.some(b => b.text === '文'.repeat(edits) + target.text));
      assert.equal(digest(bytes), initial);
      assert.equal(digest(sample(drawing)), original);
    } finally { cold?.close(); doc.close() }
  });
}
