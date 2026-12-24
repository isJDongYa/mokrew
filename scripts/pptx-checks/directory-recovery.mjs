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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { sha256 as digest } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output: out, build } = decks('directory-recovery');
const { createPptxDocumentSession: open } = await session();
const { recoverPptxDirectory: repair } = await installed('growth.document.pptx/dist/engine/pptxRuntime/parser/recoverDirectory.js');
const source=read('pptx-36-dispatch-package.pptx');
const name='regressions/parser-source/pptx-36-truncated-package.pptx';
const damaged=read(name);
assert.deepEqual(damaged,source.subarray(0,-67));
const directory=source.readUInt32LE(source.length-6);
const passes=[],rejections=[];
const flip=(offset)=>{
  const copy=Buffer.from(damaged);
  copy[offset]^=1;
  return copy;
};
function reject(label,bytes,signal){
  const input=digest(bytes);
  let message;
  try { repair(bytes,signal) } catch(e){message=e.message}
  assert.ok(message,label);
  assert.equal(digest(bytes),input);
  rejections.push({label,message,input});
}
reject('healthy package',source);
reject('cut inside slide data',damaged.subarray(0,directory-12));
reject('partial local records',damaged.subarray(0,63));
reject('changed payload',flip(30+damaged.readUInt16LE(26)+damaged.readUInt16LE(28)));
reject('unknown compression',flip(8));
reject('encrypted entry',flip(6));
reject('wrong local name',flip(30));
reject('wrong directory name',flip(directory+46));
reject('conflicting metadata',flip(directory+16));
reject('missing central directory',damaged.subarray(0,directory));
reject('aborted',damaged,AbortSignal.abort());
for(const end of [directory+4,directory+45,directory+75,damaged.length,source.length-22,source.length-1]){
  const input=source.subarray(0,end),before=digest(input);
  assert.throws(()=>open(name,input));
  const {bytes,parts,slides}=repair(input);
  assert.equal(parts,39);
  assert.equal(slides,2);
  assert.equal(digest(input),before);
  assert.ok(Buffer.from(bytes).subarray(0,directory).equals(source.subarray(0,directory)));
  const file=join(out,'recovered-'+end+'.pptx');
  writeFileSync(file,bytes);
  const disk=readFileSync(file);
  assert.deepEqual(unzipSync(disk),unzipSync(source));
  const doc=open(file,disk);
  try{
    const overview=doc.preview({view:'pptx-agent-ast',selector:{scope:'overview'}}).pptx;
    assert.equal(overview.slides.total,2);
    assert.equal(doc.ast().presentation.slides.length,2);
    assert.equal(doc.state().dirty,false);
    assert.equal(digest(doc.serialize()),digest(disk));
    passes.push({end,parts,slides,input:before,output:digest(disk)});
  }finally{doc.close()}
}
writeFileSync(join(out,'directory-recovery.json'),JSON.stringify({build,
  name,directory,original:digest(source),passes,rejections},null,2)+'\n');
console.log('PPTX directory recovery',passes.length,'complete copies,',rejections.length,'safe rejections');
