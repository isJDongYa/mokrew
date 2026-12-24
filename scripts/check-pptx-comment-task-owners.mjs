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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const file=join(fixtures,'regressions/xsd-comment-extensions/pptx-comment-change-moniker-owners.pptx');
const original=readFileSync(file);
const before=readOoxmlArchive(original);
const owner='ppt/comments/thread1.xml';
const xml=entries=>Buffer.from(entries.get(owner)).toString();
const history=entries=>xml(entries).match(/<p228:taskDetails.*?<\/p228:taskDetails>/su)?.[0];
const thread=doc=>doc.ast().presentation.slides.find(page=>page.id==='256').modernComments[0];
const reactions=comment=>comment.reactions.map(item=>[item.type,item.authorId,item.createdAt]);
const query=(doc,id)=>doc.preview({view:'pptx-agent-ast',selector:{scope:'comments',slideId:'256',commentId:id,limit:20}}).pptx.comment;
const change=(doc,cmd)=>{
  const prior=doc.ast();
  assert.ok(doc.preflight(cmd).changed);
  assert.strictEqual(doc.ast(),prior);
  const result=doc.apply(cmd);
  assert.ok(result.changed);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),prior);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
};
mkdirSync(out,{recursive:true});
test('P194 local thread task history and reaction owners',()=>{
  const doc=open(file,original);
  const report={source:sha(original),history:sha(history(before)),steps:[]};
  try{
    const initial=thread(doc);
    const [reply]=initial.replies;
    const events=initial.taskHistory;
    report.events=events;
    assert.deepEqual(events.map(event=>event.kind),['add','title','date','asgn','pcntCmplt','undo','pcntCmplt']);
    assert.deepEqual(events.map(event=>event.commentId),[initial.id,initial.id,initial.id,initial.id,reply.id,reply.id,initial.id]);
    assert.equal(events[1].value,'Verify calibration before dispatch');
    assert.equal(events[3].assigneeId,reply.authorId);
    assert.equal(events[4].value,'20%');
    assert.equal(events[5].undoEventId,events[4].id);
    assert.equal(events[6].value,'35%');
    const expectedHistory=query(doc,initial.id).taskHistory.items;
    assert.ok(expectedHistory.every(event=>event.anchorStatus==='matched'&&
      event.targetNodeId===(event.commentId===initial.id?initial:reply).meta.nodeId));
    const target={slideId:'256',commentId:initial.id};
    const add=(author,type)=>({kind:'presentation.addModernCommentReaction',...target,authorName:author.authorName,
      authorUserId:author.authorUserId,authorProviderId:author.authorProviderId,reactionType:type,createdAt:'2026-09-22T10:30:00Z'});
    const remove=(author,type)=>({kind:'presentation.deleteModernCommentReaction',...target,authorId:author.authorId,reactionType:type});
    const check=(other,expected)=>{
      const current=thread(other);
      assert.deepEqual(reactions(current.replies[0]),reactions(reply));
      assert.deepEqual(reactions(current).map(([type,id])=>[type,id]),expected);
      const agent=query(other,current.id);
      assert.deepEqual(agent.taskHistory.items,expectedHistory);
      assert.deepEqual(agent.reactions.items.map(r=>[r.type,r.authorId,r.createdAt]),reactions(current));
      assert.equal(query(other,reply.id).taskHistory,undefined);
      assert.equal(query(other,reply.id).reactions.items[0].type,'👍');
      assert.deepEqual(current.taskHistory,events);
    };
    const A=initial.authorId,B=reply.authorId;
    const steps=[
      [add(initial,'✅'),[['✅',B],['✅',A]]],
      [add(initial,'👍'),[['✅',B],['✅',A],['👍',A]]],
      [remove(reply,'✅'),[['✅',A],['👍',A]]],
      [remove(initial,'👍'),[['✅',A]]],
      [remove(initial,'✅'),[]],
      [add(reply,'✅'),[['✅',B]]],
    ];
    const prior=doc.ast();
    assert.throws(()=>doc.apply(add(reply,'✅')),/already reacted/u);
    assert.throws(()=>doc.apply(remove(initial,'✅')),/not found/u);
    assert.strictEqual(doc.ast(),prior);
    for(const [i,[cmd,expected]] of steps.entries()){
      change(doc,cmd);
      check(doc,expected);
      const log={i,operation:cmd.kind,expected,writes:[]};
      for(const archiveMode of ['full','incremental']){
        const file='comments-'+i+'-'+archiveMode+'.pptx',path=join(out,file);
        writeFileSync(path,doc.serialize({archiveMode}));
        const bytes=readFileSync(path),entries=readOoxmlArchive(bytes);
        assert.deepEqual([...entries.keys()].sort(),[...before.keys()].sort());
        assert.deepEqual([...entries.keys()].filter(path=>sha(entries.get(path))!==sha(before.get(path))),[owner]);
        assert.equal(history(entries),history(before));
        const reopened=open(path,bytes);
        try{check(reopened,expected)}finally{reopened.close()}
        log.writes.push({file,sha256:sha(bytes),part:sha(entries.get(owner))});
      }
      report.steps.push(log);
    }
    const stale=readOoxmlArchive(original);
    const anchor='<p228:comment id="'+initial.id+'"';
    stale.set(owner,Buffer.from(xml(stale).replace(anchor,'<p228:comment id="{EE900000-AAAA-4444-BBBB-0123456789CD}"')));
    const source=writeOoxmlArchive(stale);
    const other=open('stale.pptx',source);
    try{
      assert.equal(query(other,initial.id).taskHistory.items[0].anchorStatus,'missing');
      assert.equal(query(other,reply.id).taskHistory,undefined);
      assert.deepEqual(other.serialize(),source);
      report.stale=sha(source);
    }finally{other.close()}
    assert.deepEqual(readFileSync(file),original);
    writeFileSync(join(out,'standard-comment-reactions.json'),JSON.stringify(report,null,2)+'\n');
  }finally{doc.close()}
});
