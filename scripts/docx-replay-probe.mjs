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
// Optional, second-pass test instrumentation. Retain one successful command
// per kind. After the test completes replay it in a separate session on a
// freshly opened copy. Never persist command payloads, paths or document text.
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { registerHooks } from 'node:module';
import { threadId } from 'node:worker_threads';
import { isDeepStrictEqual } from 'node:util';
import { unzipSync } from 'fflate';

const dest=process.env.MOKREW_DOCX_REPLAY_DIR;
if(!dest) throw new Error('Set MOKREW_DOCX_REPLAY_DIR for isolated replay');
// Replay against a second real installation only when a reference was supplied.
// Load it before the capture hook to avoid capturing its own commands.
const referenceTree = process.env.MOKREW_DOCX_REFERENCE_TREE;
let reference;
if (referenceTree) {
  const path = realpathSync(referenceTree);
  if (path === realpathSync(process.env.MOKREW_DOCUMENT_TREE)) throw new Error('Choose two distinct installations');
  const session = join(path, 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js');
  reference = {
    open: (await import(pathToFileURL(session))).createDocxDocumentSession,
    build: readFileSync(join(path,'tree-lock.sha256'),'utf8').trim(),
  };
}
const key=Symbol.for('mokrew.docx.capture-replay');
const cases=new Map();
let replaying=false;
globalThis[key]=entry=>{
  if(replaying) return;
  const ops=entry.command.kind==='document.batch'?entry.command.commands:[entry.command];
  const kinds=ops.map(op=>op.kind);
  if(kinds.every(k=>cases.has(k)))return;
  const record={...entry,kinds,command:structuredClone(entry.command)};
  for(const k of kinds) if(!cases.has(k))cases.set(k,record);
};
registerHooks({load(url,ctx,next){
  const result=next(url,ctx);
  if(!/\/dist\/engine\/docxRuntime\/session\.js$/u.test(url))return result;
  const token='history.push(Object.freeze({ before, after: snapshot() }));';
  const code=Buffer.from(result.source).toString();
  if(!code.includes(token))throw new Error('DOCX replay probe is out of date');
  const source=code.replace(token,token+`
    if(!encryptedSource) globalThis[Symbol.for('mokrew.docx.capture-replay')]({
      before, after:snapshot(), command, receipt, filePath, clock:options.clock, sourceByteLength,
      original:before.ast===originalAst?originalBytes:undefined,
      compile:compileDocxArchive,open:createDocxDocumentSession
    });
  `);
  return {...result,source};
}});
const hash=data=>createHash('sha256').update(data).digest('hex');
const parts=bytes=>Object.fromEntries(Object.entries(unzipSync(bytes)).map(([name,data])=>[name,hash(data)]));
const normalized=word=>JSON.parse(JSON.stringify(word,(k,v)=>k==='sourceSpan'?undefined:v));
function firstDifference(a,b,path=''){
  if(isDeepStrictEqual(a,b))return;
  if(!a||!b||typeof a!=='object'||typeof b!=='object')return path||'/';
  for(const name of new Set([...Object.keys(a),...Object.keys(b)])){
    const diff=firstDifference(a[name],b[name],path+'/'+name);
    if(diff)return diff;
  }
  return path||'/';
}
function compareInstalled(entry, bytes) {
  const clock = { now: () => new Date('2026-02-03T04:05:06Z') };
  function project(open) {
    const session = open(entry.filePath,Buffer.from(bytes),{clock,sourceByteLength:entry.sourceByteLength});
    try {
      const result = session.apply(structuredClone(entry.command));
      const output = session.save();
      const cold = open(entry.filePath,output,{clock});
      try {
        return {changed:result.changed, parts:[...result.changedParts].sort(),
          projection:normalized(cold.preview().word), relations:cold.ast().container.relationshipSets};
      } finally { cold.close(); }
    } finally { session.close(); }
  }
  const previous = project(reference.open), current = project(entry.open);
  return {build:reference.build, source:hash(bytes), difference:firstDifference(previous,current) ?? null};
}
function verify(entry){
  const {before,after,command,receipt,filePath,clock,original,compile,open}=entry;
  const row={sample:basename(filePath),commands:entry.kinds,changed:receipt.changedParts,states:[]};
  let session, directory;
  const check=(value,issue)=>{if(!value)throw new Error(issue)};
  const mark=step=>{
    row.step=step;
    const {revision,cursor,dirty}=session.state();
    const semantic=hash(JSON.stringify(normalized(session.preview().word)));
    const relations=hash(JSON.stringify(session.ast().container.relationshipSets));
    row.states.push({step,revision,cursor,dirty,semantic,relations});
  };
  try{
    row.step='baseline';
    const input=original??compile(before.ast,before.sourceEntries,'incremental');
    row.sourceHash=hash(input);
    if (reference) {
      row.step='compare-installations';
      row.comparison=compareInstalled(entry,input);
      check(!row.comparison.difference,'installation-mismatch');
    }
    // FILESIZE reads the last acknowledged file, even if the replay
    // bootstrap had to compile an unsaved intermediate AST.
    session=open(filePath,input,{clock,sourceByteLength:entry.sourceByteLength});
    const originalAst=session.ast();
    mark('open');
    row.step='apply';
    const actual=session.apply(command,{expectedRevision:session.state().revision});
    check(actual.changed,'replay-noop');
    const applied=session.ast();
    mark('read');
    check(applied !== originalAst && session.state().dirty,'ast-not-published');
    row.sameParts=isDeepStrictEqual([...actual.changedParts].sort(),[...receipt.changedParts].sort());
    row.sameSource=firstDifference(normalized(after.ast.word),normalized(applied.word));
    check(session.undo()&&session.ast()===originalAst,'undo');
    mark('undo');
    check(session.redo()&&session.ast()===applied,'redo');
    mark('redo');
    mkdirSync(dest,{recursive:true});
    directory=mkdtempSync(join(dest,'roundtrip-'));
    const copy=join(directory,basename(filePath));
    const bytes=session.saveAs(copy);
    row.savedHash=hash(bytes);
    writeFileSync(copy,bytes,{flag:'wx'});
    check(hash(readFileSync(copy))===row.savedHash,'save-as-bytes');
    mark('save-as');
    const prior=parts(input), next=parts(bytes);
    row.diff=[...new Set([...Object.keys(prior),...Object.keys(next)])].filter(k=>prior[k]!==next[k]);
    check(row.diff.every(k=>actual.changedParts.includes(k)),'unreported-change');
    const projection=normalized(session.preview().word);
    session.close();
    row.step='reopen';
    session=open(copy,readFileSync(copy),{clock});
    mark('cold');
    row.mismatch=firstDifference(projection,normalized(session.preview().word));
    check(!row.mismatch,'cold-projection');
    check(isDeepStrictEqual(applied.container.relationshipSets,session.ast().container.relationshipSets),'cold-relationships');
    check(hash(session.serialize())===row.savedHash,'cold-pass-through');
    row.step='edit-again';
    const text='复验第二次保存';
    const followup={kind:'word.insertParagraph',text};
    const protection=session.ast().word.settings?.documentProtection;
    if(protection?.enforcement && !protection.hash && !protection.hashValue){
      const base=session.ast(), initial=session.state();
      let refused=false;
      try{session.apply(followup)}catch{refused=true}
      check(refused && session.ast()===base && isDeepStrictEqual(initial,session.state()),'protection-unchanged');
      mark('forbidden-edit-refused');
      // These test fixtures explicitly use password-free editing restrictions.
      session.apply({kind:'word.setDocumentProtection',protection:null});
      mark('stop-test-protection');
    }
    session.apply(followup);
    mark('second-edit');
    const final=session.save();
    row.finalHash=hash(final);
    mark('second-save');
    session.close();
    writeFileSync(copy,final);
    check(hash(readFileSync(copy))===row.finalHash,'second-save-bytes');
    session=open(copy,readFileSync(copy),{clock});
    mark('second-cold');
    check(session.ast().word.blocks.some(b=>b.text===text),'second-edit-missing');
    check(row.states.at(-1).semantic===row.states.at(-2).semantic,'second-cold-projection');
    check(row.sameParts,'replay-parts');
    check(!row.sameSource,'replay-projection');
    row.ok=true;
  }catch(error){
    row.ok=false;
    row.error=error.code??error.name;
    row.at=error.stack?.split('\n')[1]?.trim().split(' (')[0]?.slice(0,90);
    if(/^[a-z-]+$/u.test(error.message))row.reason=error.message;
  }finally{
    session?.close();
    if(directory)rmSync(directory,{recursive:true,force:true});
  }
  return row;
}
process.once('beforeExit',()=>{
  replaying=true;
  if(!cases.size)return;
  const results=[...new Set(cases.values())].map(verify);
  mkdirSync(dest,{recursive:true});
  writeFileSync(join(dest,process.pid+'-'+threadId+'.json'),JSON.stringify(results,null,2));
  const failed=results.filter(r=>!r.ok);
  console.log('DOCX isolated replay:',results.length,'attempted,',failed.length,'need inspection');
  if(failed.length)process.exitCode=1;
});
