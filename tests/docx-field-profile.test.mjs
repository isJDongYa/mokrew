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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {wordFieldProfile} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-field-profile.js';

const file={workspaceId:'review',id:'record-1',path:'reports/register.docx',version:'v1'};
const profile={name:'River station',initials:'RS',address:'Reference desk\nLock 7'};

test('Word field values follow a normal save only within the same workspace and window',()=>{
  const app={};
  const start=wordFieldProfile(app,file);
  start.save(profile);
  const reopen=fields=>wordFieldProfile(app,{...file,id:'new-session',...fields});
  assert.deepEqual(reopen({}).read(),profile);
  assert.deepEqual(wordFieldProfile({},file).read(),{});
  assert.deepEqual(reopen({workspaceId:'other'}).read(),{});
  assert.deepEqual(reopen({path:'other.docx'}).read(),{});
  assert.deepEqual(reopen({version:'replaced'}).read(),{});
  start.saved({...file,path:'other.docx',version:'v2'});
  assert.deepEqual(reopen({path:'other.docx',version:'v2'}).read(),{});
  start.saved({...file,version:'v2'});
  assert.deepEqual(start.read(),{});
  const same=reopen({version:'v2'});
  assert.deepEqual(same.read(),profile);
  same.save({name:' ',address:'',initials:''});
  assert.deepEqual(reopen({version:'v2'}).read(),{});
});

test('Untitled Word documents retain separate field information and reject malformed changes atomically',()=>{
  const app={},draft={...file,path:undefined};
  const first=wordFieldProfile(app,draft);
  first.save({...profile,address:'Reference desk\r\nLock 7'});
  for(const value of [{address:'line\u0000break'},{initials:'a'.repeat(33)},{name:'a\nb'}]){
    assert.throws(()=>first.save(value));
    assert.deepEqual(first.read(),profile);
  }
  first.read().name='detached';
  assert.deepEqual(first.read(),profile);
  assert.deepEqual(wordFieldProfile(app,{...draft,id:'second'}).read(),{});
});
