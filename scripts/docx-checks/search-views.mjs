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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'search-views');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const file='docx-50-cedar-well-find-replace.docx';
const input=readFileSync(join(checkFiles.fixtures,file));
const open=(bytes=input)=>createDocxDocumentSession(file,bytes);
const paragraphId='word:para:00005002';
const match=(s,query,opts={})=>s.read({scope:'search',query,...opts}).word;
const replace=ranges=>({kind:'word.replaceFoundRanges',ranges,replacement:'Intake'});

test('Search normalizes across runs, maps source offsets, and pins options to the continuation',()=>{
  const s=open();
  const source='😀Cafe\u0301 ＣＡＦÉ café 💧👨‍👦';
  s.apply({kind:'word.setParagraph',paragraphId,runs:[
    {text:'😀Ca'},{text:'fe',italic:true},{text:source.slice(6),bold:true}
  ]});
  const folded={exactWidth:false};
  const all=match(s,'CAFÉ',folded).items;
  assert.deepEqual(all.map(hit=>[hit.expectedText,hit.startOffset,hit.endOffset]),
    [['Cafe\u0301',2,7],['ＣＡＦÉ',8,12],['café',13,17]]);
  assert.deepEqual(match(s,'Café',{matchCase:true}).items,[all[0]]);
  assert.deepEqual(match(s,'CAFE\u0301',{...folded,matchCase:true}).items,[all[1]]);
  assert.equal(match(s,'👦').items.length,0);
  assert.equal(match(s,'👨‍👦').items.length,1);
  const first=match(s,'CAFÉ',{...folded,limit:1});
  assert.deepEqual(match(s,'CAFÉ',{...folded,cursor:first.nextCursor}).items,all.slice(1));
  for(const options of [{exactWidth:true},{...folded,matchCase:true}]){
    assert.throws(()=>match(s,'CAFÉ',{...options,cursor:first.nextCursor}),/续读位置/u);
  }
  for(const key of ['matchCase','exactWidth']){
    assert.throws(()=>match(s,'CAFÉ',{[key]:'no'}),new RegExp(key));
    assert.throws(()=>s.read({scope:'body',[key]:false}),new RegExp(key));
  }
  const read=doc=>doc.read({scope:'paragraph',id:paragraphId}).word.text;
  s.apply(replace(all));assert.equal(read(s),'😀Intake Intake Intake 💧👨‍👦');
  s.undo();assert.equal(read(s),source);s.redo();
  const cold=open(s.save());assert.equal(read(cold),read(s));
  cold.close();s.close();
});

test('A projected result and a range captured before tracking or protection cannot be silently applied',()=>{
  const s=open();
  const [editable]=match(s,'Valve').items;
  assert.ok(editable.replacementCandidate);
  const reject=ranges=>{
    const state=s.state();
    assert.throws(()=>s.apply(replace(ranges)));assert.deepEqual(s.state(),state);
  };
  for(const reviewMode of ['original','final']){
    const [hit]=match(s,'Valve',{reviewMode}).items;
    assert.equal(hit.restriction,'review-view');reject([hit]);
  }
  s.apply({kind:'word.setTrackChanges',enabled:true});
  assert.equal(match(s,'Valve').items[0].restriction,'track-changes');reject([editable]);s.undo();
  s.apply({kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}});
  assert.equal(match(s,'Valve').items[0].restriction,'document-protected');reject([editable]);s.undo();
  const before=match(s,'Intake').items.length;
  s.apply(replace([editable]));assert.equal(match(s,'Intake').items.length,before+1);s.close();
});
