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
import {test} from 'node:test';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const sheetId='workbook:sheet:1',stamp='2026-12-15T12:00:00.000Z';
const run=(s,name,fields)=>s.apply({kind:'sheet.'+name,sheetId,...fields});
const read=(s,scope,params={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,...params}}).xlsx;
const threads=s=>read(s,'objects').items.filter(r=>r.kind==='threadedComment');
const add=(s,cell,displayName,text,parentId)=>run(s,'addThreadedComment',{cell,text,createdAt:stamp,
  author:{displayName,providerId:'None',userId:'local.private.'+displayName},...(parentId&&{parentId})});

for(const preview of [false,true])for(const mode of ['incremental','full']){
  test('C-053 create, reply, edit, resolve, shift, reopen and delete — '+mode+' preview='+preview,()=>{
    const opened=[];
    const create=bytes=>{
      const s=bytes?open('review.xlsx',bytes,{preview}):blank('review.xlsx',{preview});opened.push(s);return s;
    };
    const saved=s=>{
      const {bytes,report}=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
      return create(bytes);
    };
    try{
      let s=create();
      add(s,'C4','Ann','First');
      const root=threads(s)[0].id;
      add(s,'C4','Ben','Second',root);
      const reply=threads(s)[1].id;
      add(s,'C4','Ann','Third',reply);
      const text='x'.repeat(63)+'🌸 changed';
      run(s,'setThreadedCommentText',{commentId:reply,text});
      const rows=threads(s);
      assert.equal(rows.length,3);
      assert.equal(rows[0].personId,rows[2].personId);
      assert.notEqual(rows[1].personId,rows[0].personId);
      const check=(s,cell,done)=>{
        const records=threads(s);
        assert.deepEqual(records.map(r=>r.id),rows.map(r=>r.id));
        assert.deepEqual(records.map(r=>r.text),['First',text,'Third']);
        assert.deepEqual(records.map(r=>r.parentId),[undefined,root,reply]);
        assert.deepEqual(records.map(r=>r.author),['Ann','Ben','Ann']);
        for(const r of records){
          const one=read(s,'object',{query:r.id,limit:1});
          for(const field of ['author','createdAt','personId','parentId','done','reference'])assert.equal(one[field],r[field],field);
          assert.equal(r.done,done);assert.equal(r.createdAt,stamp);assert.equal(r.reference,cell);
          assert.doesNotMatch(JSON.stringify([one,r]),/local\.private|providerId/);
          if(r.id===reply){
            assert.equal(one.nextOffset,63);
            assert.equal(one.text+read(s,'object',{query:r.id,offset:one.nextOffset}).text,text);
          }
        }
      };
      check(s,'C4',false);
      run(s,'setThreadedCommentDone',{commentId:root,done:true});
      assert.throws(()=>add(s,'C4','Ann','blocked',root),/Reopen/);
      s=saved(s);check(s,'C4',true);
      run(s,'insertRows',{beforeRow:2,count:2});
      check(s,'C6',true);
      s.undo();check(s,'C4',true);
      s.redo();check(s,'C6',true);
      s=saved(s);check(s,'C6',true);
      run(s,'setThreadedCommentDone',{commentId:root,done:false});
      check(s,'C6',false);
      s=saved(s);check(s,'C6',false);
      assert.throws(()=>run(s,'deleteThreadedComment',{commentId:root}),/deleteReplies/);
      check(s,'C6',false);
      run(s,'deleteThreadedComment',{commentId:reply,deleteReplies:true});
      assert.deepEqual(threads(s).map(m=>m.id),[root]);
      s.undo();check(s,'C6',false);
      run(s,'deleteThreadedComment',{commentId:root,deleteReplies:true});
      assert.deepEqual(threads(s),[]);
      s=saved(s);
      assert.deepEqual(threads(s),[]);
      assert.equal(s.ast().worksheets.get(sheetId).persons.length,0);
    }finally{for(const s of opened)s.close();}
  });
}
