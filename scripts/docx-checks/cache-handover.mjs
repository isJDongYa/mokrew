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
import { buildId, installed } from '../document-check.mjs';
// Compare the web pagination adapter with the format implementation using
// measured lines from the desktop wordProfile scenario on the same tree.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { startWordReflow } = await installed('growth.document.docx/dist/ui/word/render/word-reflow.js');
const { startDocxReflow, docxLineRules, docxLayoutProfiles, docxOrphanLines } = await installed('docx-shared/dist/reflow.js');

const dir=resolve(process.argv[2]),dest=resolve(process.argv[3]);
const build=buildId();
const before=JSON.parse(readFileSync(join(dir,'profile.json')));
const bytes=readFileSync(join(dir,'profile.docx'));
const hash=data=>createHash('sha256').update(data).digest('hex');
assert.equal(before.build,build);
assert.equal(hash(bytes),before.events.find(e=>e.step==='saved').sha);
const session=open(before.name,bytes),ast=session.ast(),{word}=ast;
const current=before.events.find(e=>e.step==='reopened');
const page=before.events.find(e=>e.step==='published-standard').first;
const p=word.blocks.find(b=>b.id===current.pid);
assert.equal(p.text,current.text);
const physical=page.items.find(i=>i.paragraphId===p.id).physical;
const trace={build,name:before.name,sample:hash(bytes),id:p.id,physical,lines:current.layout.lines,passes:[],profiles:[]};
const cache={};
const standard=docxLayoutProfiles.standard,desktop=docxLayoutProfiles.desktop;
const alternative={id:'local-sample',version:'1',orphanLines:1};
for(const policy of [standard,desktop,alternative]){
  trace.profiles.push({id:policy.id,text:docxLineRules({}, {},p.text,policy),punctuation:docxLineRules({}, {},'记录。',policy),
    explicit:docxLineRules({wordWrap:false},{},p.text,policy),orphan:docxOrphanLines({},policy),explicitOrphan:docxOrphanLines({widowControl:true},policy)});
}
const [s,d,a]=trace.profiles;
assert.equal(d.text.source,'consecutive-digits');
assert.equal(a.orphan,1);
assert.equal(d.orphan,2);
assert.deepEqual(a.text,s.text);
for(const r of [d,a]){
  assert.deepEqual(r.punctuation,s.punctuation);
  assert.deepEqual(r.explicit,s.explicit);
  assert.equal(r.explicitOrphan,2);
}
function compare(start,profile,used,anchor='next'){
  const pass=start(cache,word,{environment:page.environment,layoutProfile:profile});
  const input=JSON.stringify({id:p.id,text:p.text,runs:p.runs,language:p.language});
  const first='anchor/'+p.id;
  const value=pass.measure(first,input,()=>current.layout.lines);
  assert.deepEqual(value,current.layout.lines);
  const flow=JSON.stringify({section:page.sectionId,physical,used,anchor,labels:page.label,source:input});
  const old=pass.lookup(first,flow,physical,false);
  if(!old)pass.store(first,{input:flow,used,advances:[],trailing:0});
  const stats=JSON.parse(pass.finish());
  assert.ok(stats.published);
  trace.passes.push({adapter:start===startWordReflow,policy:profile.id,used,anchor,stats});
  return stats;
}
const extent=current.layout.lines.at(-1).y-current.layout.lines[0].y;
assert.ok(extent>0);
assert.equal(compare(startWordReflow,standard,extent).reason,'cold');
let result=compare(startDocxReflow,standard,extent);
assert.equal(result.reused,1);
assert.equal(result.restored,1);
result=compare(startWordReflow,standard,extent+1);
assert.equal(result.reused,1);
assert.equal(result.restored,0);
result=compare(startDocxReflow,standard,extent+1,'different');
assert.equal(result.restored,0);
for(const profile of [desktop,alternative,standard]){
  const next=compare(startWordReflow,profile,extent);
  assert.deepEqual(next.invalidatedBy,['layoutProfile']);
  assert.equal(next.restored,0);
  assert.equal(next.reused,0);
}
const key='anchor/'+p.id;
cache.last.metrics.get(key).value=[{start:-1}];
cache.last.schema=-7;
result=compare(startDocxReflow,standard,extent);
assert.equal(result.reason,'schema');
assert.equal(result.reused,0);
assert.equal(result.restored,0);
assert.equal(session.ast(),ast);
assert.deepEqual(session.serialize(),bytes);
assert.equal(session.state().dirty,false);
trace.disk=hash(readFileSync(join(dir,'profile.docx')));
assert.equal(trace.sample,trace.disk);
writeFileSync(dest,JSON.stringify(trace,null,2)+'\n');
console.log('DOCX-07-BR-04 DOCX-07-CP-04',trace.passes.length,trace.profiles.length,trace.sample);
