import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',path+'.js')));
const {recoverPptxDirectory:repair}=await load('parser/recoverDirectory');
const {createPptxDocumentSession:open}=await load('session');
const dir=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const source=readFileSync(join(dir,'pptx-36-dispatch-package.pptx'));
const name='regressions/parser-source/pptx-36-truncated-package.pptx';
const damaged=readFileSync(join(dir,name));
assert.deepEqual(damaged,source.subarray(0,-67));
const directory=source.readUInt32LE(source.length-6);
const digest=data=>createHash('sha256').update(data).digest('hex');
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
    assert.equal(digest(doc.serialize()),digest(disk));
    passes.push({end,parts,slides,input:before,output:digest(disk)});
  }finally{doc.close()}
}
writeFileSync(join(out,'directory-recovery.json'),JSON.stringify({build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
  name,directory,original:digest(source),passes,rejections},null,2)+'\n');
console.log('PPTX directory recovery',passes.length,'complete copies,',rejections.length,'safe rejections');
