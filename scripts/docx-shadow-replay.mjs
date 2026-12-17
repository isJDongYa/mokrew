// Optional test-only check of historical projection differences. A fixed
// clock and the exact same command and input isolate engine changes from
// fixture revisions, generated timestamps and differences between test runs.
// Preload only for a local suite. Neither application imports this module.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve,basename} from 'node:path';
import {pathToFileURL} from 'node:url';
import {registerHooks} from 'node:module';

const directory=resolve(process.env.MOKREW_DOCX_SHADOW_OUTPUT);
const base=resolve(process.env.MOKREW_DOCX_SHADOW_TREE);
const current=resolve(process.env.MOKREW_DOCUMENT_TREE);
assert.notEqual(base,current);
const sessionPath='node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const {createDocxDocumentSession:old}=await import(pathToFileURL(join(base,sessionPath)));
const suite=basename(process.argv[1]).replace(/^check-docx-|\.mjs$/gu,'');
const historical=JSON.parse(readFileSync(join(directory,'family-comparison.json'),'utf8'));
const targets=Object.values(historical.families).flatMap(f=>f.pairs).filter(p=>p.suite===suite&&['projection','relations'].includes(p.difference));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const diff=(a,b,p='',found=[])=>{
  if(a===b)return found;
  if(a&&b&&typeof a==='object'&&typeof b==='object'){
    for(const k of new Set([...Object.keys(a),...Object.keys(b)])){
      if(k!=='sourceSpan')diff(a[k],b[k],p+'/'+k,found);
    }
  }else found.push(p);
  return found;
};
const key=Symbol.for('mokrew.docx.shadow');
let checking=false;
const receipts=[],pending=[];
globalThis[key]=entry=>{
  if(checking)return;
  const {command,filePath,sourceByteLength,original,compile,before,open}=entry;
  const item=targets.find(p=>p.kind===command.kind&&p.sample===basename(filePath));
  if(!item)return;
  const snapshot=structuredClone(command);
  // Replay after suite assertions, so the extra imports cannot affect metrics.
  pending.push(()=>{
    if(!targets.includes(item))return;
    const input=original??compile(before.ast,before.sourceEntries,'incremental');
    if(sha(input)!==item.after.source)return;
    targets.splice(targets.indexOf(item),1);
    const clock={now:()=>new Date('2026-02-03T04:05:06Z')};
    const project=create=>{
      const s=create(filePath,input,{clock,sourceByteLength});
      const result=s.apply(structuredClone(snapshot));
      const bytes=s.save();
      const t=create(filePath,bytes,{clock});
      const word=t.preview().word;
      const graph=t.ast().container.relationshipSets;
      t.close();s.close();
      return {word,graph,parts:result.changedParts.slice().sort(),output:sha(bytes)};
    };
    const a=project(old),b=project(open);
    assert.deepEqual(a.graph,b.graph);
    assert.deepEqual(a.parts,b.parts);
    const differences=diff(a.word,b.word);
    receipts.push({suite,kind:item.kind,sample:item.sample,source:sha(input),parts:a.parts,previous:a.output,current:b.output,differences});
  });
};
registerHooks({load(url,ctx,next){
  const result=next(url,ctx);
  if(url!==pathToFileURL(join(current,sessionPath)).href)return result;
  const token='history.push(Object.freeze({ before, after: snapshot() }));';
  const code=Buffer.from(result.source).toString();
  if(!code.includes(token))throw new Error('DOCX comparison probe is out of date');
  return {...result,source:code.replace(token,token+
    "if(!encryptedSource) globalThis[Symbol.for('mokrew.docx.shadow')]({before,command,filePath,sourceByteLength,original:before.ast===originalAst?originalBytes:undefined,compile:compileDocxArchive,open:createDocxDocumentSession});")};
}});
process.once('beforeExit',()=>{
  checking=true;
  for(const task of pending)task();
  writeFileSync(join(directory,'shadow-'+suite+'.json'),JSON.stringify({base,current,receipts,missing:targets.map(t=>t.kind)},null,2)+'\n');
  if(targets.length)process.exitCode=1;
});
